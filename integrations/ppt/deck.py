"""Render a structured local outline to editable, widescreen PowerPoint slides."""

import argparse
import json
import math
import os
import re
import sys
import tempfile
import unicodedata
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


def units(text):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in text)


def lines(text, width):
    return sum(max(1, (units(line) + width - 1) // width) for line in text.split("\n"))


def string(obj, key, required=False):
    value = obj.get(key, "")
    if not isinstance(value, str) or (required and not value.strip()):
        raise ValueError(f"Expected text in '{key}'")
    return value


def format_paragraph(paragraph, size, color, bold=False):
    font = paragraph.font
    font.name = "Microsoft YaHei"
    font.size = Pt(size)
    font.bold = bold
    font.color.rgb = RGBColor.from_string(color)
    # python-pptx's name setter writes only a:latin. Set the East Asian face too.
    east_asian = OxmlElement("a:ea")
    east_asian.set("typeface", font.name)
    font._rPr.insert_element_before(
        east_asian, "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:extLst"
    )


def textbox(slide, x, y, w, h, content, size=22, color="1D3042", bold=False):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = shape.text_frame
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.margin_left = frame.margin_top = frame.margin_bottom = frame.margin_right = 0
    frame.text = content
    for paragraph in frame.paragraphs:
        format_paragraph(paragraph, size, color, bold)
    return shape


def image_project(folder):
    images = {}
    for path in (folder / "origin_image").iterdir():
        match = re.fullmatch(
            r"slide_(\d+)\.(?:png|jpe?g|gif|bmp)", path.name, re.IGNORECASE
        )
        if match and path.is_file():
            page = int(match[1])
            if page in images:
                raise ValueError(f"Duplicate slide image for page {page}")
            images[page] = path
    if not images or sorted(images) != list(range(1, len(images) + 1)):
        raise ValueError(
            "origin_image requires consecutive slide images starting at page 1"
        )
    notes = {}
    speech = folder / "speech.md"
    if speech.exists():
        page = None
        for line in speech.read_text(encoding="utf-8-sig").splitlines():
            heading = re.match(
                r"^#{2,4}\s*(?:Slide\s*(\d+)|第\s*(\d+)\s*页)(?=\s|[:：]|$)",
                line.strip(),
                re.IGNORECASE,
            )
            if heading:
                page = int(heading[1] or heading[2])
                if page not in images or page in notes:
                    raise ValueError(
                        f"Unmatched or duplicate speaker notes for page {page}"
                    )
                notes[page] = []
            elif page is not None:
                notes[page].append(line)
        if not notes and speech.read_text(encoding="utf-8-sig").strip():
            raise ValueError(
                "speech.md needs page headings such as '## Slide 1: Title'"
            )
    return [
        {
            "title": f"Slide {page}",
            "layout": "full-image",
            "image": str(images[page].resolve()),
            "notes": "\n".join(notes.get(page, [])).strip(),
        }
        for page in sorted(images)
    ]


def add_chart(slide, spec):
    types = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
    }
    if not isinstance(spec, dict) or set(spec) - {"type", "categories", "series"}:
        raise ValueError("chart accepts type, categories and series")
    kind = spec.get("type", "column")
    labels = spec.get("categories")
    if (
        kind not in types
        or not isinstance(labels, list)
        or not labels
        or not all(isinstance(label, str) and label.strip() for label in labels)
    ):
        raise ValueError("chart needs column, bar or line and nonempty category labels")
    series = spec.get("series")
    if not isinstance(series, list) or not series:
        raise ValueError("chart needs at least one data series")
    data = CategoryChartData()
    data.categories = labels
    for item in series:
        title = string(item, "name", True)
        values = item.get("values")
        if (
            not isinstance(values, list)
            or len(values) != len(labels)
            or not all(
                v is None or (type(v) in (int, float) and math.isfinite(v))
                for v in values
            )
        ):
            raise ValueError(
                f"Series {title} needs one finite number or null per category"
            )
        data.add_series(title, values)
    chart = slide.shapes.add_chart(
        types[kind], Inches(0.7), Inches(1.4), Inches(11.9), Inches(5.6), data
    ).chart
    chart.has_legend = len(series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    if kind == "line":
        # Isolated observations on either side of a missing value still need a visible point.
        for series in chart.series:
            series.marker.style = XL_MARKER_STYLE.CIRCLE
            series.marker.size = 6
            series.smooth = False
    chart.value_axis.has_major_gridlines = True


def render_slide(prs, item, root):
    if not isinstance(item, dict):
        raise TypeError("Expected a slide object")
    unknown = set(item) - {
        "title",
        "subtitle",
        "notes",
        "image",
        "caption",
        "table",
        "chart",
        "points",
        "layout",
    }
    if unknown:
        raise ValueError(f"Unknown slide fields: {sorted(unknown)}")
    title = string(item, "title", True)
    notes = string(item, "notes")
    subtitle = string(item, "subtitle")
    picture = string(item, "image")
    caption = string(item, "caption")
    points = item.get("points", [])
    table = item.get("table")
    chart = item.get("chart")
    if not isinstance(points, list) or any(
        not isinstance(p, str) or not p.strip() for p in points
    ):
        raise ValueError("points must be a list of nonempty strings")
    kind = item.get("layout") or (
        "photo"
        if picture
        else "table"
        if table is not None
        else "chart"
        if chart is not None
        else "points"
        if points
        else "cover"
    )
    if kind == "full-image":
        if (
            not picture
            or points
            or caption
            or subtitle
            or table is not None
            or chart is not None
        ):
            raise ValueError("full-image accepts title, image and notes")
        path = root / picture
        with Image.open(path) as image:
            w, h = image.size
        scale = min(prs.slide_width / w, prs.slide_height / h)
        width, height = round(w * scale), round(h * scale)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_picture(
            str(path),
            (prs.slide_width - width) // 2,
            (prs.slide_height - height) // 2,
            width,
            height,
        ).name = title
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        return
    if kind not in {"cover", "points", "photo", "table", "chart"}:
        raise ValueError(f"Unknown layout '{kind}'")
    if (
        picture
        and kind != "photo"
        or table is not None
        and kind != "table"
        or chart is not None
        and kind != "chart"
        or points
        and kind not in {"points", "photo"}
    ):
        raise ValueError("Slide fields conflict with the selected layout")
    if caption and not picture or subtitle and kind != "cover":
        raise ValueError("caption requires an image and subtitle requires a cover")
    if lines(title, 46 if kind != "cover" else 35) > (1 if kind != "cover" else 2):
        raise ValueError("Title exceeds the layout capacity")
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor.from_string(
        "163C4B" if kind == "cover" else "FAFBF9"
    )
    if kind == "cover":
        textbox(slide, 0.8, 2.05, 11.7, 1.65, title, 39, "FFFFFF", True)
        if subtitle:
            if lines(subtitle, 68) > 2:
                raise ValueError("Subtitle exceeds two lines")
            textbox(slide, 0.82, 4.1, 11.4, 1.1, subtitle, 21, "D2EBE6")
    else:
        textbox(slide, 0.65, 0.45, 12.0, 0.68, title, 30, bold=True)
        if kind in {"points", "photo"}:
            narrow = kind == "photo"
            if kind == "points" and not points:
                raise ValueError("The points layout needs at least one point")
            y = 1.65
            for point in points:
                length = lines(point, 31 if narrow else 73)
                height = length * 0.44 + 0.18
                if y + height > 6.95:
                    raise ValueError("Body exceeds available space; split the slide")
                textbox(slide, 0.72, y, 5.1 if narrow else 11.9, height, point, 21)
                y += height + 0.17
            if narrow:
                if not picture:
                    raise ValueError("The photo layout needs a local image")
                path = root / picture
                with Image.open(path) as image:
                    w, h = image.size
                scale = min(6.15 / w, 4.1 / h)
                x, y = 6.42 + (6.15 - w * scale) / 2, 1.45 + (4.1 - h * scale) / 2
                slide.shapes.add_picture(
                    str(path),
                    Inches(x),
                    Inches(y),
                    Inches(w * scale),
                    Inches(h * scale),
                )
                if caption:
                    if lines(caption, 48) > 3:
                        raise ValueError("Caption exceeds three lines")
                    textbox(slide, 6.42, 5.85, 6.15, 1.0, caption, 15, "365764")
        elif kind == "chart":
            add_chart(slide, chart)
        elif kind == "table":
            if (
                not isinstance(table, list)
                or not 1 <= len(table) <= 10
                or not isinstance(table[0], list)
                or not 1 <= len(table[0]) <= 6
            ):
                raise ValueError("table requires 1–10 rows and 1–6 columns")
            cols = len(table[0])
            if any(
                not isinstance(row, list)
                or len(row) != cols
                or any(not isinstance(v, str) for v in row)
                for row in table
            ):
                raise ValueError("table rows must have the same number of text cells")
            heights = [
                0.26 + 0.30 * max(lines(v, max(5, int(94 / cols) - 3)) for v in row)
                for row in table
            ]
            if sum(heights) > 5.45:
                raise ValueError("Table exceeds available space; split the slide")
            grid = slide.shapes.add_table(
                len(table),
                cols,
                Inches(0.65),
                Inches(1.45),
                Inches(12),
                Inches(sum(heights)),
            ).table
            for r, row in enumerate(table):
                grid.rows[r].height = Inches(heights[r])
                for c, value in enumerate(row):
                    cell = grid.cell(r, c)
                    cell.text = value
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor.from_string(
                        "22545B" if r == 0 else "EDF3F1"
                    )
                    for p in cell.text_frame.paragraphs:
                        format_paragraph(
                            p, 16, "FFFFFF" if r == 0 else "19323A", r == 0
                        )
    if notes:
        slide.notes_slide.notes_text_frame.text = notes


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("outline", type=Path)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()
    try:
        if (
            args.out.suffix.lower() != ".pptx"
            or args.out.resolve() == args.outline.resolve()
        ):
            raise ValueError("--out must be a separate .pptx file")
        folder_input = args.outline.is_dir()
        if folder_input:
            items = image_project(args.outline)
        else:
            outline = json.loads(args.outline.read_text(encoding="utf-8-sig"))
            items = outline["slides"]
        if not isinstance(items, list) or not items:
            raise ValueError("slides must be a nonempty list")
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.3333), Inches(7.5)
        if folder_input:
            with Image.open(items[0]["image"]) as first:
                if abs(first.width / first.height - 4 / 3) < 0.02:
                    prs.slide_width = Inches(10)
        for i, item in enumerate(items, 1):
            try:
                render_slide(prs, item, args.outline.parent)
            except (ValueError, TypeError, OSError) as e:
                raise ValueError(f"Slide {i}: {e}") from e
        with tempfile.NamedTemporaryFile(
            dir=args.out.parent, suffix=".pptx", delete=False
        ) as f:
            staging = Path(f.name)
        try:
            prs.save(staging)
            if len(Presentation(staging).slides) != len(items):
                raise ValueError("Saved deck page count mismatch")
            os.replace(staging, args.out)
        finally:
            staging.unlink(missing_ok=True)
        data = {"path": str(args.out.resolve()), "slides": len(items)}
        print(
            json.dumps({"success": True, "data": data}, ensure_ascii=False)
            if args.json
            else data["path"]
        )
        return 0
    except Exception as e:  # noqa: BLE001 -- return the CLI error envelope
        if args.json:
            print(json.dumps({"success": False, "error": str(e)}, ensure_ascii=False))
        else:
            print(f"Error: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
