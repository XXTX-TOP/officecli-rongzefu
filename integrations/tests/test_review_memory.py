"""Check the installed skill's local review loop with real workbooks and isolated storage."""

import concurrent.futures
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook

SCRIPT = (
    Path(__file__).resolve().parents[2]
    / "plugins/project-office/skills/project-office/scripts/review.py"
)


class ReviewMemoryTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.env = dict(
            os.environ,
            PROJECT_OFFICE_STATE_DIR=str(self.root / "state"),
            OFFICECLI_SKIP_UPDATE="1",
        )

    def run_tool(self, *args, status=0):
        proc = subprocess.run(
            [sys.executable, SCRIPT, *args],
            env=self.env,
            text=True,
            capture_output=True,
            timeout=30,
            check=False,
        )
        self.assertEqual(proc.returncode, status, proc.stdout + proc.stderr)
        return json.loads(proc.stdout)

    def cli(self, *args):
        subprocess.run(
            [self.env.get("OFFICECLI", "officecli"), *args, "--json"],
            env=self.env, check=True, capture_output=True, timeout=30,
        )

    def test_word_recheck_preserves_input_and_reports_real_project_path(self):
        doc = self.root / "文书.docx"
        self.cli("project", "init", "--dir", self.root, "--name", "甲项目")
        self.cli("create", doc)
        with ZipFile(doc) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        parts["word/document.xml"] = parts["word/document.xml"].replace(
            b"<w:body>", b"<w:body><w:p><w:r><w:br /><w:tab /></w:r></w:p>", 1
        )
        with ZipFile(doc, "w") as z:
            for n, contents in parts.items():
                z.writestr(n, contents)
        before = doc.read_bytes()
        checked = self.run_tool("check", doc)["review"]["data"]
        self.assertEqual(checked["file"], str(doc.absolute()))
        self.assertEqual(checked["project"], "甲项目")
        self.assertEqual(before, doc.read_bytes())
        folder = self.root / "其他"
        folder.mkdir()
        self.cli("project", "init", "--dir", folder, "--name", "乙项目")
        checked = self.run_tool("check", doc, "--dir", folder)["review"]["data"]
        self.assertEqual(checked["project"], "乙项目")
        self.assertEqual(before, doc.read_bytes())

    def test_missing_part_cannot_pass_by_repairing_the_review_copy(self):
        doc = self.root / "缺少部件.docx"
        self.cli("create", doc)
        with ZipFile(doc) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        part = "_rels/.rels"
        end = parts[part].rindex(b"</")
        missing = (
            b'<Relationship Id="rIdMissing" Target="missing.xml" '
            b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"/>'
        )
        parts[part] = parts[part][:end] + missing + parts[part][end:]
        with ZipFile(doc, "w") as z:
            for name, payload in parts.items():
                z.writestr(name, payload)
        before = doc.read_bytes()
        result = self.run_tool("check", doc, status=1)
        self.assertFalse(result["review"]["success"])
        self.assertEqual(before, doc.read_bytes())

    def test_actual_checks_deduplicate_and_clear_only_after_successful_inspection(self):
        case = str(self.root / "原稿.xlsx")
        file = self.root / "修订.xlsx"
        book = Workbook()
        book.active.title = "复核"
        book.active.append(["{{事项}}", "#REF!", "=1+2"])
        book.save(file)
        self.assertEqual(self.run_tool("guide", "excel")["lessons"], [])
        self.assertFalse((self.root / "state").exists())
        first = self.run_tool("check", file, "--case", case, status=1)
        self.assertEqual(first["recorded_changes"], 3)
        self.assertEqual(
            self.run_tool("check", file, "--case", case, status=1)["recorded_changes"],
            0,
        )
        file.rename(self.root / "原始备份.xlsx")
        self.run_tool("check", file, "--case", case, status=1)
        listing = self.run_tool("guide", "excel")["lessons"]
        self.assertEqual(
            {x["topic"] for x in listing if x["open"]},
            {
                "inspection-unavailable",
                "excel-error",
                "formula-cache",
                "template-field",
            },
        )
        self.assertNotIn("{{事项}}", json.dumps(listing, ensure_ascii=False))
        book.active["A1"] = "事项已填"
        book.active["B1"] = 2
        book.active["C1"] = 3
        book.save(file)
        self.assertEqual(
            self.run_tool("check", file, "--case", case)["recorded_changes"], 4
        )
        self.assertEqual(
            self.run_tool("check", file, "--case", case)["recorded_changes"], 0
        )
        timeline = self.run_tool("history", "excel", "--case", case)["events"]
        self.assertEqual(len(timeline), 8)
        self.assertIn("复核!B1", json.dumps(timeline, ensure_ascii=False))
        for row in self.run_tool("guide", "office")["lessons"]:
            self.assertEqual((row["cases"], row["open"]), (1, 0))

    def test_visual_findings_and_verified_methods_are_available_next_time(self):
        topic = [
            "note",
            "ppt",
            "--case",
            "chart-demo",
            "--topic",
            "缺测点",
            "--finding",
            "第2页",
        ]
        with concurrent.futures.ThreadPoolExecutor(max_workers=3) as pool:
            results = list(pool.map(lambda _: self.run_tool(*topic), range(3)))
        self.assertEqual(sum(r["recorded_changes"] for r in results), 1)
        self.run_tool(*topic, "--verified-fix", "启用标记并渲染复检")
        self.run_tool(
            "note",
            "ppt",
            "--case",
            "second-deck",
            "--topic",
            "缺测点",
            "--finding",
            "第5页",
        )
        lesson = self.run_tool("guide", "ppt")["lessons"][0]
        self.assertEqual(
            (lesson["cases"], lesson["open"], lesson["verified_method"]),
            (2, 1, "启用标记并渲染复检"),
        )
        self.assertEqual(self.run_tool("guide", "word")["lessons"], [])
        self.assertEqual(
            [
                e["state"]
                for e in self.run_tool("history", "ppt", "--case", "chart-demo")[
                    "events"
                ]
            ],
            ["open", "verified"],
        )


if __name__ == "__main__":
    unittest.main()
