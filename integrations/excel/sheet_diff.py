"""Compare workbook data and formulas. Row and column numbers in reports are one-based."""

import argparse
import csv
import datetime
import difflib
import html
import json
import sys
from collections import Counter
from pathlib import Path


def column(number):
    letters = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def cell(value, kind=None):
    if value is None or value == "":
        return None
    if kind is None:
        if isinstance(value, bool):
            kind = "boolean"
        elif isinstance(value, (int, float)):
            kind = "number"
        elif isinstance(value, (datetime.date, datetime.time, datetime.timedelta)):
            kind = "date"
            value = str(value)
        else:
            kind = "text"
    return (kind, value)


def excel_cell(c):
    value = c.value
    if c.data_type == "f":
        if not isinstance(value, str):
            attributes = dict(value)
            if getattr(value, "text", None) is not None:
                attributes["text"] = value.text
            value = json.dumps(attributes, sort_keys=True, ensure_ascii=False)
        return cell(value, "formula")
    return cell(value, "error" if c.data_type == "e" else None)


def read_book(path):
    ext = path.suffix.lower()
    if ext in {".csv", ".tsv"}:
        with path.open(encoding="utf-8-sig", newline="") as f:
            reader = csv.reader(
                f, delimiter="\t" if ext == ".tsv" else ",", strict=True
            )
            return {"Table": [tuple(cell(v) for v in row) for row in reader]}
    if ext == ".xls":
        import xlrd

        book = xlrd.open_workbook(path, on_demand=True)

        def legacy(c):
            if c.ctype == xlrd.XL_CELL_DATE:
                return cell(xlrd.xldate_as_datetime(c.value, book.datemode))
            if c.ctype == xlrd.XL_CELL_BOOLEAN:
                return cell(bool(c.value))
            if c.ctype == xlrd.XL_CELL_ERROR:
                return cell(
                    xlrd.error_text_from_code.get(c.value, str(c.value)), "error"
                )
            return cell(c.value)

        try:
            return {
                s.name: [tuple(legacy(c) for c in s.row(i)) for i in range(s.nrows)]
                for s in book.sheets()
            }
        finally:
            book.release_resources()
    if ext not in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        raise ValueError(f"Unsupported workbook extension: {ext}")
    from openpyxl import load_workbook

    book = load_workbook(path, read_only=True, data_only=False)
    try:
        result = {}
        for sheet in book.worksheets:
            sheet.reset_dimensions()
            result[sheet.title] = [
                tuple(excel_cell(c) for c in row) for row in sheet.rows
            ]
        return result
    finally:
        book.close()


def get(row, index):
    return row[index] if index is not None and index < len(row) else None


def show(c):
    return "" if c is None else str(c[1])


def fields(rows, header):
    width = max(
        (
            max((i + 1 for i, c in enumerate(row) if c is not None), default=0)
            for row in rows
        ),
        default=0,
    )
    labels = rows[header - 1] if 0 < header <= len(rows) else ()
    counts = Counter()
    result = {}
    for i in range(width):
        label = get(labels, i)
        counts[label] += 1
        result[(label, counts[label])] = i
    return result


def alignment(left, right):
    """Match equal sequences first, then pair replacements inside each unmatched interval."""
    for _, i, j, k, l in difflib.SequenceMatcher(None, left, right, autojunk=False).get_opcodes():
        for d in range(max(j - i, l - k)):
            yield (i + d if i + d < j else None, k + d if k + d < l else None)


def key_index(rows, pos, name, key):
    indexed = {get(r, pos): i for i, r in rows}
    if None in indexed or len(indexed) != len(rows):
        raise ValueError(f"{name}: missing or duplicate '{key}' value")
    return indexed


def report(old, new, header, key, selected):
    changes = []

    def add(sheet, kind, old_at="", new_at="", before=None, after=None):
        changes.append(
            {
                "sheet": sheet,
                "kind": kind,
                "old_at": old_at,
                "new_at": new_at,
                "before": before,
                "after": after,
            }
        )

    sheets = list(dict.fromkeys([*old, *new]))
    if selected:
        if selected not in sheets:
            raise ValueError(f"Unknown sheet: {selected}")
        sheets = [selected]
    for name in sheets:
        if name not in old or name not in new:
            add(name, "sheet_added" if name in new else "sheet_removed")
            rows = new[name] if name in new else old[name]
            for n, row in enumerate(rows, 1):
                if any(row):
                    values = {
                        column(i + 1): c for i, c in enumerate(row) if c is not None
                    }
                    if name in new:
                        add(name, "row_added", new_at=str(n), after=values)
                    else:
                        add(name, "row_removed", old_at=str(n), before=values)
            continue
        a, b = old[name], new[name]
        ac, bc = fields(a, header), fields(b, header)
        common = [c for c in ac if c in bc]
        before_order = {c: i for i, c in enumerate(common)}
        after_order = {c: i for i, c in enumerate(c for c in bc if c in ac)}
        all_cols = list(dict.fromkeys([*ac, *bc]))
        for col in all_cols:
            if col not in ac:
                add(name, "column_added", new_at=column(bc[col] + 1), after=col[0])
            elif col not in bc:
                add(name, "column_removed", old_at=column(ac[col] + 1), before=col[0])
            elif before_order[col] != after_order[col]:
                add(
                    name,
                    "column_moved",
                    column(ac[col] + 1),
                    column(bc[col] + 1),
                    col[0],
                    col[0],
                )

        # Preserve all preamble rows. Header cells themselves are compared as column identities.
        pairs = [
            (n if n < len(a) else None, n if n < len(b) else None)
            for n in range(min(max(len(a), len(b)), max(header - 1, 0)))
        ]
        ar = [(i, r) for i, r in enumerate(a) if i >= header and any(r)]
        br = [(i, r) for i, r in enumerate(b) if i >= header and any(r)]
        if key:
            matches = [c for c in common if show(c[0]) == key]
            if len(matches) != 1 or any(
                sum(show(c[0]) == key for c in cols) != 1 for cols in (ac, bc)
            ):
                raise ValueError(
                    f"{name}: key column '{key}' must occur once on each side"
                )

            ak, bk = (
                key_index(ar, ac[matches[0]], name, key),
                key_index(br, bc[matches[0]], name, key),
            )
            old_order = {k: i for i, k in enumerate(k for k in ak if k in bk)}
            new_order = {k: i for i, k in enumerate(k for k in bk if k in ak)}
            for k in dict.fromkeys([*ak, *bk]):
                pairs.append((ak.get(k), bk.get(k)))
                if k in old_order and old_order[k] != new_order[k]:
                    add(name, "row_moved", str(ak[k] + 1), str(bk[k] + 1), k, k)
        else:

            def signatures(rows, cols, common):
                return [tuple(get(r, cols[c]) for c in common) for _, r in rows]

            pairs.extend(
                (
                    ar[i][0] if i is not None else None,
                    br[j][0] if j is not None else None,
                )
                for i, j in alignment(
                    signatures(ar, ac, common), signatures(br, bc, common)
                )
            )
        for i, j in pairs:
            if i is None or j is None:
                row = b[j] if i is None else a[i]
                values = {column(n + 1): c for n, c in enumerate(row) if c is not None}
                if i is None:
                    add(name, "row_added", new_at=str(j + 1), after=values)
                else:
                    add(name, "row_removed", old_at=str(i + 1), before=values)
                continue
            for col in all_cols:
                left, right = get(a[i], ac.get(col)), get(b[j], bc.get(col))
                if left != right:
                    add(
                        name,
                        "cell_changed",
                        f"{column(ac[col] + 1)}{i + 1}" if col in ac else "",
                        f"{column(bc[col] + 1)}{j + 1}" if col in bc else "",
                        left,
                        right,
                    )
    return {"summary": dict(Counter(c["kind"] for c in changes)), "changes": changes}


def display(value):
    if isinstance(value, dict):
        return " · ".join(f"{k}={show(v)}" for k, v in value.items())
    return show(value)


def write_html(path, result):
    import tempfile
    from os import replace

    rows = []
    for c in result["changes"]:
        vals = [
            c["sheet"],
            c["kind"],
            c["old_at"],
            display(c["before"]),
            c["new_at"],
            display(c["after"]),
        ]
        rows.append(
            "<tr>" + "".join("<td>" + html.escape(v) + "</td>" for v in vals) + "</tr>"
        )
    document = """<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>工作簿差异</title>
<style>body{font:15px system-ui;margin:2rem;color:#172332}table{border-collapse:collapse;width:100%}
th,td{border:1px solid #b8c5cc;padding:.5rem;text-align:left;white-space:pre-wrap;overflow-wrap:anywhere}
thead{position:sticky;top:0;background:#eaf0f4}td:nth-child(4){background:#fff1eb}td:nth-child(6){background:#eaf7ee}
input{padding:.45rem;margin-bottom:1rem}</style><h1>工作簿差异</h1>"""
    document += f'<p>共 {len(rows)} 项差异</p><label>筛选 <input type="search" id="filter"></label>'
    document += (
        "<table><thead><tr>"
        + "".join(
            "<th>" + h + "</th>"
            for h in ["工作表", "变更类型", "原位置", "原内容", "新位置", "新内容"]
        )
        + "</tr></thead><tbody>"
    )
    document += (
        "".join(rows)
        + """</tbody></table><script>document.querySelector('#filter').oninput=e=>{
const q=e.target.value.toLowerCase();for(const r of document.querySelector('tbody').rows){
r.hidden=!r.textContent.toLowerCase().includes(q)}}</script></html>"""
    )
    with tempfile.NamedTemporaryFile(
        mode="w", encoding="utf-8", dir=path.parent, delete=False
    ) as f:
        tmp = Path(f.name)
    try:
        tmp.write_text(document, encoding="utf-8")
        replace(tmp, path)
    finally:
        tmp.unlink(missing_ok=True)


def main():
    p = argparse.ArgumentParser()
    p.add_argument("before", type=Path)
    p.add_argument("after", type=Path)
    p.add_argument("--sheet")
    p.add_argument("--header-row", type=int, default=1)
    p.add_argument("--key")
    p.add_argument("--html", type=Path)
    p.add_argument("--json", action="store_true")
    args = p.parse_args()
    try:
        if args.header_row < 0:
            raise ValueError("--header-row must be 0 or a positive row number")
        if args.html and (
            args.html.suffix.lower() != ".html"
            or args.html.resolve() in (args.before.resolve(), args.after.resolve())
        ):
            raise ValueError("--html requires a separate .html file")
        old, new = read_book(args.before), read_book(args.after)
        text_types = {".csv", ".tsv"}
        old_text, new_text = (
            p.suffix.lower() in text_types for p in (args.before, args.after)
        )
        if old_text != new_text:
            workbook = new if old_text else old
            if not args.sheet and len(workbook) != 1:
                raise ValueError(
                    "Select a workbook sheet with --sheet when comparing a text table"
                )
            name = args.sheet or next(iter(workbook))
            if name not in workbook:
                raise ValueError(f"Unknown sheet: {name}")
            if old_text:
                old = {name: old["Table"]}
            else:
                new = {name: new["Table"]}
            args.sheet = name
        result = report(old, new, args.header_row, args.key, args.sheet)
        if args.html:
            write_html(args.html, result)
        if args.json:
            print(
                json.dumps(
                    {"success": True, "data": result},
                    ensure_ascii=False,
                    allow_nan=False,
                )
            )
        else:
            print("Differences:", len(result["changes"]))
            for c in result["changes"]:
                print(
                    c["sheet"],
                    c["kind"],
                    c["old_at"],
                    display(c["before"]),
                    c["new_at"],
                    display(c["after"]),
                    sep="\t",
                )
    except Exception as e:  # noqa: BLE001 -- return the CLI error envelope
        if args.json:
            print(json.dumps({"success": False, "error": str(e)}, ensure_ascii=False))
        else:
            print(f"Error: {e}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
