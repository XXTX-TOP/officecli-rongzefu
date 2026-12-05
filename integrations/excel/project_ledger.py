"""Make a filterable workbook from CSV/TSV, keeping source record numbers and pictures."""

import argparse
import csv
import re
import sys
from pathlib import Path

import xlsxwriter
from xlsxwriter.image import Image


def sheet_name(label, used):
    stem = (
        re.sub(r"[\[\]:*?/\\\x00-\x1f]", "_", label).strip("' ")[:31].rstrip("' ")
        or "未分类"
    )
    name = stem
    index = 1
    while name.casefold() in used:
        index += 1
        suffix = f" ({index})"
        name = stem[: 31 - len(suffix)] + suffix
    used.add(name.casefold())
    return name


def make_sheet(book, name, header, records, source, photo_index, text_format):
    sheet = book.add_worksheet(name)
    columns = ["源记录行", *header]
    if photo_index is not None:
        columns.append("附图")
    sheet.freeze_panes(1, 1)
    sheet.set_row(0, 24)
    sheet.set_column(0, 0, 12)
    for i, heading in enumerate(header, 1):
        sheet.set_column(i, i, max(15, min(45, len(heading) * 2 + 10)))
    if photo_index is not None:
        sheet.set_column_pixels(len(columns) - 1, len(columns) - 1, 168)
    for idx, (number, values) in enumerate(records, 1):
        sheet.write_number(idx, 0, number)
        for col, value in enumerate(values, 1):
            if sheet.write_string(idx, col, value, text_format) != 0:
                raise ValueError(
                    f"Record {number}, column {col}: value exceeds Excel limits"
                )
        if photo_index is not None and values[photo_index].strip():
            image = Image(str(source.parent / values[photo_index]))
            scale = min(
                156 / (image.width * 96 / image.x_dpi),
                88 / (image.height * 96 / image.y_dpi),
                1,
            )
            sheet.set_row_pixels(idx, 100)
            sheet.insert_image(
                idx,
                len(columns) - 1,
                image,
                {
                    "x_scale": scale,
                    "y_scale": scale,
                    "x_offset": 4,
                    "y_offset": 4,
                    "object_position": 4,
                    "description": f"{source.name} · 源记录行 {number}",
                },
            )
    table_columns = [{"header": h} for h in columns]
    if records:
        if (
            sheet.add_table(
                0,
                0,
                len(records),
                len(columns) - 1,
                {"columns": table_columns, "style": "Table Style Medium 2"},
            )
            != 0
        ):
            raise ValueError(f"Could not add table to {name}")
    else:
        sheet.write_row(0, 0, columns)
        sheet.autofilter(0, 0, 0, len(columns) - 1)


def build(args):
    source = args.source
    if source.suffix.lower() not in {".csv", ".tsv"}:
        raise ValueError("Input must be a UTF-8 CSV or TSV file")
    with source.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(
            f, delimiter="\t" if source.suffix.lower() == ".tsv" else ",", strict=True
        )
        header = next(reader, [])
        reserved = {"源记录行"}
        if args.photo_column:
            reserved.add("附图")
        names = [name.strip().casefold() for name in header]
        if (
            not header
            or "" in names
            or len(set(names)) != len(header)
            or any(len(h) > 255 for h in header)
            or reserved.intersection(names)
        ):
            raise ValueError(
                "Use unique, nonempty column headers (up to 255 characters). 源记录行 and generated 附图 are reserved."
            )
        if len(header) + 1 + bool(args.photo_column) > 16384:
            raise ValueError("Too many columns for an Excel worksheet")
        photo = header.index(args.photo_column) if args.photo_column else None
        category = header.index(args.group) if args.group else None
        rows = []
        groups = {}
        for number, values in enumerate(reader, 2):
            if not values:
                continue
            if len(values) != len(header):
                raise ValueError(
                    f"Record {number}: expected {len(header)} fields, got {len(values)}"
                )
            record = (number, values)
            rows.append(record)
            if category is not None:
                groups.setdefault(values[category], []).append(record)
        if len(rows) > 1048575:
            raise ValueError("Too many records for an Excel worksheet")
    with xlsxwriter.Workbook(
        args.out, {"strings_to_formulas": False, "strings_to_urls": False}
    ) as book:
        book.set_properties(
            {"title": args.project or source.stem, "comments": f"Source: {source.name}"}
        )
        fmt = book.add_format({"text_wrap": True, "valign": "vcenter"})
        used = {"总表", "history"}
        make_sheet(book, "总表", header, rows, source, photo, fmt)
        for label, subset in groups.items():
            make_sheet(
                book, sheet_name(label, used), header, subset, source, photo, fmt
            )


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("source", type=Path)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--project")
    parser.add_argument("--group")
    parser.add_argument("--photo-column")
    args = parser.parse_args()
    try:
        build(args)
    except Exception as exc:  # noqa: BLE001 -- present a concise diagnostic to the command
        print(str(exc), file=sys.stderr)
        sys.exit(1)
