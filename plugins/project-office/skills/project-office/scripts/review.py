"""Remember Office review outcomes locally and reuse verified methods on the next task."""

import argparse
import hashlib
import json
import os
import shutil
import sqlite3
import subprocess
import sys
import tempfile
from collections import defaultdict
from contextlib import closing
from pathlib import Path

ADVICE = {
    "schema": "从报错部件和位置定位生成步骤，在副本上修复，再重新打开并校验。",
    "template-field": "生成前核对模板所需字段，保存后检查正文、表格、页眉页脚和备注。",
    "excel-error": "检查错误单元格的引用、输入和公式，重算并复核受影响的汇总。",
    "formula-cache": "核对缺缓存公式。涉及交付数值时，用表格软件重算保存，再核对结果。",
    "inspection-unavailable": "先确认文件已保存、格式受支持、工具可运行，再执行文件检查。",
    "check-finding": "按文件检查给出的位置回到源材料核实，再复检成稿。",
}
FORMATS = ("word", "excel", "ppt", "office")
EXTENSIONS = {
    "word": {".docx", ".doc", ".docm", ".dotx", ".rtf", ".odt"},
    "excel": {".xlsx", ".xlsm", ".xls", ".xlsb", ".csv", ".tsv", ".ods"},
    "ppt": {".pptx", ".ppt", ".pptm", ".odp"},
}
SCHEMA = """
CREATE TABLE IF NOT EXISTS event (
 id INTEGER PRIMARY KEY, format TEXT NOT NULL, item TEXT NOT NULL, source TEXT NOT NULL,
 topic TEXT NOT NULL, state TEXT NOT NULL, evidence TEXT NOT NULL, fix TEXT NOT NULL,
 recorded TEXT NOT NULL DEFAULT (strftime('%Y-%m-%dT%H:%M:%fZ', 'now'))
);
CREATE INDEX IF NOT EXISTS event_case ON event(format, item, source, topic, id);
"""


def db_path():
    location = os.environ.get("PROJECT_OFFICE_STATE_DIR")
    folder = Path(location) if location else Path.home() / ".local/share/project-office"
    return folder.expanduser().resolve() / "reviews.sqlite3"


def case_id(case):
    # A stable path/identifier supports repeated checks; the database does not store the path.
    value = os.path.normcase(str(Path(case).expanduser().resolve()))
    return hashlib.sha256(os.fsencode(value)).hexdigest()


def format_of(file):
    return next(
        (fmt for fmt, exts in EXTENSIONS.items() if file.suffix.lower() in exts),
        "office",
    )


def record(fmt, case, source, observations, complete=False):
    path = db_path()
    path.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
    with closing(sqlite3.connect(path, timeout=15)) as db, db:
        db.executescript(SCHEMA)
        db.execute("BEGIN IMMEDIATE")
        item = case_id(case)
        prior = {
            topic: (state, evidence, fix)
            for topic, state, evidence, fix in db.execute(
                """SELECT topic,state,evidence,fix FROM event WHERE id IN
                   (SELECT MAX(id) FROM event WHERE format=? AND item=? AND source=? GROUP BY topic)""",
                (fmt, item, source),
            )
        }
        if complete:
            for topic, (state, _, _) in prior.items():
                if state == "open" and topic not in observations:
                    observations[topic] = ("cleared", [], "")
        changed = 0
        for topic, (state, details, fix) in observations.items():
            value = (
                state,
                json.dumps(details, ensure_ascii=False, sort_keys=True),
                fix,
            )
            if prior.get(topic) == value:
                continue
            db.execute(
                "INSERT INTO event(format,item,source,topic,state,evidence,fix) VALUES (?,?,?,?,?,?,?)",
                (fmt, item, source, topic, *value),
            )
            changed += 1
    return changed


def has_history(db):
    return (
        db.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='event'"
        ).fetchone()
        is not None
    )


def history(fmt, case):
    path = db_path()
    if not path.is_file():
        return []
    with closing(
        sqlite3.connect(path.as_uri() + "?mode=ro", uri=True, timeout=15)
    ) as db:
        if not has_history(db):
            return []
        rows = db.execute(
            "SELECT recorded,source,topic,state,evidence,fix FROM event WHERE format=? AND item=? ORDER BY id",
            (fmt, case_id(case)),
        ).fetchall()
    return [
        {
            "time": when,
            "source": source,
            "topic": topic,
            "state": state,
            "evidence": json.loads(evidence),
            "verified_method": fix or None,
        }
        for when, source, topic, state, evidence, fix in rows
    ]


def guide(fmt):
    path = db_path()
    if not path.is_file():
        return []
    with closing(
        sqlite3.connect(path.as_uri() + "?mode=ro", uri=True, timeout=15)
    ) as db:
        if not has_history(db):
            return []
        rows = db.execute(
            """
            WITH latest AS (
                SELECT MAX(id) AS id FROM event
                WHERE (?='office' OR format IN (?, 'office')) GROUP BY format,item,source,topic
            )
            SELECT e.format,e.source,e.topic,COUNT(*),SUM(e.state='open'),
                   (SELECT f.fix FROM event f WHERE f.format=e.format AND f.source=e.source
                    AND f.topic=e.topic AND f.fix<>'' ORDER BY f.id DESC LIMIT 1)
            FROM event e JOIN latest ON latest.id=e.id
            GROUP BY e.format,e.source,e.topic ORDER BY COUNT(*) DESC,MAX(e.id) DESC
            """,
            (fmt, fmt),
        ).fetchall()
    return [
        {
            "format": f,
            "source": source,
            "topic": t,
            "cases": count,
            "open": opened,
            "verified_method": fix,
            "next_check": ADVICE.get(t) if source == "check" else None,
        }
        for f, source, t, count, opened, fix in rows
    ]


def revision(path):
    info = path.stat()
    return info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns


def inspect_file(args):
    executable = (
        os.environ.get("OFFICECLI")
        or shutil.which("officecli")
        or str(Path.home() / ".local/bin/officecli")
    )
    original = args.file.absolute()
    try:
        if not original.is_file():
            raise ValueError(f"找不到需要复核的文件 {original}")
        # Earlier OfficeCLI builds could normalize Word XML or repair broken
        # package relationships on open. Keep them away from the source file.
        # Resolve the project from the original directory, never the temp dir.
        with tempfile.TemporaryDirectory(prefix="office-review-") as folder:
            snapshot = Path(folder) / original.name
            source_version = revision(original)
            shutil.copyfile(original, snapshot)
            snapshot.chmod(0o400)
            inspected_version = revision(snapshot)
            try:
                proc = subprocess.run(
                    [executable, "project", "check", snapshot, "--json", "--dir", args.dir or original.parent],
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    check=False,
                    timeout=180,
                )
                if revision(snapshot) != inspected_version:
                    raise ValueError("检查程序改写了临时副本，无法确认原件是否通过。请核对文档结构。")
                if revision(original) != source_version:
                    raise ValueError("检查期间原文件有变动，请保存最新版本后重新复核。")
            finally:
                # Windows requires a writable file for removal.
                snapshot.chmod(0o600)
        report = json.loads(proc.stdout)
        data = report.get("data") if isinstance(report, dict) else None
        if isinstance(data, dict) and "file" in data:
            data["file"] = str(original)
        complete = (
            isinstance(data, dict)
            and isinstance(data.get("issues"), list)
            and isinstance(data.get("details"), dict)
            and proc.returncode in (0, 1)
        )
        if not complete and not (isinstance(report, dict) and report.get("error")):
            raise ValueError("OfficeCLI did not return a complete inspection")
    except (OSError, ValueError, subprocess.TimeoutExpired) as exc:
        report, data, complete = (
            {"success": False, "error": {"message": str(exc)}},
            None,
            False,
        )
    findings = defaultdict(list)
    if complete:
        for issue in data["issues"]:
            if issue.startswith("Schema "):
                topic = "schema"
            elif "{{" in issue:
                topic = "template-field"
            elif format_of(args.file) == "excel" and "!" in issue:
                topic = "excel-error"
            else:
                topic = "check-finding"
            findings[topic].append(issue)
        for sheet in data["details"].get("worksheets", []):
            findings["formula-cache"].extend(
                f"{sheet['name']}!{cell}" for cell in sheet["missingCachedResult"]
            )
    else:
        error = report.get("error")
        # Execution errors can contain full private file paths. Retain the code, return the diagnostic to the caller.
        findings["inspection-unavailable"].append(
            error.get("code", "inspection_failed")
            if isinstance(error, dict)
            else "inspection_failed"
        )
    observations = {
        key: ("open", sorted(set(values)), "")
        for key, values in findings.items()
        if values
    }
    count = record(
        format_of(args.file), args.case or args.file, "check", observations, complete
    )
    return {"review": report, "recorded_changes": count}, 0 if complete and report.get(
        "success"
    ) else 1


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="action", required=True)
    before = sub.add_parser(
        "guide", help="Read previously observed topics and verified methods"
    )
    before.add_argument("format", choices=FORMATS)
    timeline = sub.add_parser(
        "history", help="Read evidence and state changes for one task or file"
    )
    timeline.add_argument("format", choices=FORMATS)
    timeline.add_argument("--case", required=True)
    check = sub.add_parser(
        "check", help="Review a saved DOCX, XLSX or PPTX and record changed findings"
    )
    check.add_argument("file", type=Path)
    check.add_argument("--dir", help="Project folder override for OfficeCLI")
    check.add_argument(
        "--case", help="Original path or stable identifier shared by revision copies"
    )
    note = sub.add_parser(
        "note",
        help="Record a finding or its verified solution from task or visual review",
    )
    note.add_argument("format", choices=FORMATS)
    note.add_argument("--case", required=True)
    note.add_argument("--topic", required=True, help="Short reusable issue name")
    note.add_argument(
        "--finding", required=True, help="Local, non-sensitive observation and location"
    )
    note.add_argument(
        "--verified-fix", help="Reusable method verified on reopened output"
    )
    args = parser.parse_args()
    if args.action == "guide":
        return {"lessons": guide(args.format)}, 0
    if args.action == "history":
        return {"events": history(args.format, args.case)}, 0
    if args.action == "check":
        return inspect_file(args)
    if not all(x.strip() for x in (args.case, args.finding, args.topic)) or (
        args.verified_fix is not None and not args.verified_fix.strip()
    ):
        raise ValueError("Supply nonempty case, topic, finding and method.")
    observation = (
        "verified" if args.verified_fix else "open",
        [args.finding.strip()],
        (args.verified_fix or "").strip(),
    )
    changes = record(
        args.format, args.case, "manual", {args.topic.strip(): observation}
    )
    return {"recorded_changes": changes}, 0


if __name__ == "__main__":
    try:
        result, status = main()
    except (OSError, sqlite3.Error, ValueError) as err:
        result, status = {"error": str(err)}, 2
    print(json.dumps(result, ensure_ascii=False, indent=2))
    sys.exit(status)
