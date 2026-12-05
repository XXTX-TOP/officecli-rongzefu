"""Run against an installed build with its integration engines, using only local fixtures."""

import hashlib
import json
import os
import subprocess
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

CLI = os.getenv("OFFICECLI", "officecli")


def run_cli(*args, success=True):
    process = subprocess.run(
        [CLI, *map(str, args), "--json"],
        check=False,
        capture_output=True,
        text=True,
        timeout=120,
    )
    result = json.loads(process.stdout)
    if (process.returncode == 0) != success or result["success"] != success:
        raise AssertionError((process.returncode, result, process.stderr))
    return result


def workbook(path, rows):
    book = Workbook()
    sheet = book.active
    sheet.title = "总表"
    for row in rows:
        sheet.append(row)
    book.save(path)


class IntegrationTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def test_byte_identical_word_copies(self):
        original = self.root / "before.docx"
        copy = self.root / "copy.docx"
        picture = self.root / "sample.png"
        Image.new("RGB", (48, 24), "blue").save(picture)
        run_cli("create", original)
        run_cli(
            "add", original, "/body", "--type", "paragraph", "--prop", "text=Baseline"
        )
        run_cli(
            "add",
            original,
            "/body/p[1]",
            "--type",
            "picture",
            "--prop",
            f"src={picture}",
        )
        copy.write_bytes(original.read_bytes())
        data = run_cli("view", original, "layout", "--compare", copy)["data"]
        self.assertEqual(data["pages_before"], data["pages_after"])
        for field in ("added", "changed", "removed", "regions"):
            self.assertEqual(data[field], [])
        self.assertEqual(data["regions_without_image"], 0)

    def test_keyed_workbook_comparison(self):
        before, after = self.root / "原稿.xlsx", self.root / "修订.xlsx"
        workbook(
            before, [["编号", "金额", "状态"], ["A", "=1+1", "已查"], ["B", 2, "待查"]]
        )
        workbook(
            after,
            [
                ["状态", "编号", "金额"],
                ["待查", "B", 2],
                ["新增", "C", 1],
                ["已查", "A", "=1+2"],
            ],
        )
        originals = [p.read_bytes() for p in (before, after)]
        html = self.root / "report.html"
        report = run_cli(
            "diff", before, after, "--sheet", "总表", "--key", "编号", "--html", html
        )["data"]
        self.assertEqual(report["summary"]["row_moved"], 2)
        self.assertEqual(report["summary"]["row_added"], 1)
        self.assertEqual(report["summary"]["cell_changed"], 1)
        change = next(c for c in report["changes"] if c["kind"] == "cell_changed")
        self.assertEqual((change["old_at"], change["new_at"]), ("B2", "C4"))
        self.assertEqual(change["after"], ["formula", "=1+2"])
        self.assertIn("C4", html.read_text())
        self.assertEqual(originals, [p.read_bytes() for p in (before, after)])
        workbook(after, [["编号"], ["A"], ["A"]])
        run_cli("diff", before, after, "--key", "编号", success=False)

    def test_text_table_insert_and_escaped_html(self):
        before, after = self.root / "before.csv", self.root / "after.tsv"
        before.write_text("ID,Text\n1,hello\n2,world\n")
        after.write_text("ID\tText\n1\thello\n3\t<x-row>\n2\tworld\n")
        html = self.root / "text.html"
        report = run_cli("diff", before, after, "--html", html)["data"]
        self.assertEqual(report["summary"], {"row_added": 1})
        self.assertIn("&lt;x-row&gt;", html.read_text())
        self.assertNotIn("<x-row>", html.read_text())

    def test_native_and_image_slides(self):
        image = self.root / "photo.png"
        Image.new("RGB", (320, 240), "teal").save(image)
        outline = self.root / "outline.json"
        slides = [
            {"title": "工程交付复核", "subtitle": "本周安排"},
            {"title": "复测安排", "points": ["逐项复测"], "notes": "讲稿二"},
            {"title": "现场记录", "image": image.name, "caption": "三楼资料示例"},
            {"title": "复核表", "table": [["点位", "状态"], ["三楼", "待复测"]]},
            {
                "title": "图示",
                "layout": "full-image",
                "image": image.name,
                "notes": "讲稿五",
            },
        ]
        outline.write_text(json.dumps({"slides": slides}))
        out = self.root / "deck.pptx"
        self.assertEqual(run_cli("deck", outline, "--out", out)["data"]["slides"], 5)
        deck = Presentation(out)
        self.assertAlmostEqual(deck.slide_width / deck.slide_height, 16 / 9, places=4)
        self.assertEqual(deck.slides[1].notes_slide.notes_text_frame.text, "讲稿二")
        self.assertEqual(deck.slides[3].shapes[-1].table.cell(1, 1).text, "待复测")
        self.assertEqual(deck.slides[4].shapes[0].shape_type, MSO_SHAPE_TYPE.PICTURE)
        self.assertEqual(deck.slides[4].notes_slide.notes_text_frame.text, "讲稿五")
        original = out.read_bytes()
        outline.write_text(
            json.dumps({"slides": [{"title": "缺图", "image": "missing.png"}]})
        )
        run_cli("deck", outline, "--out", out, success=False)
        self.assertEqual(out.read_bytes(), original)

    def test_image_project_page_numbers_and_notes(self):
        folder = self.root / "origin_image"
        folder.mkdir()
        for n in range(10, 0, -1):
            Image.new("RGB", (160, 120), (n, 10, 40)).save(folder / f"slide_{n}.png")
        Image.new("RGB", (90, 160)).save(folder / "sample.png")
        (self.root / "speech.md").write_text(
            "## 第10页：末页\n结束\n## Slide 2: Status\n第二页"
        )
        out = self.root / "project.pptx"
        self.assertEqual(run_cli("deck", self.root, "--out", out)["data"]["slides"], 10)
        deck = Presentation(out)
        self.assertAlmostEqual(deck.slide_width / deck.slide_height, 4 / 3)
        for n, slide in enumerate(deck.slides, 1):
            self.assertEqual(len(slide.shapes), 1)
            self.assertEqual(
                slide.shapes[0].image.blob, (folder / f"slide_{n}.png").read_bytes()
            )
        self.assertEqual(deck.slides[1].notes_slide.notes_text_frame.text, "第二页")
        self.assertEqual(deck.slides[9].notes_slide.notes_text_frame.text, "结束")
        original = hashlib.sha256(out.read_bytes()).digest()
        (folder / "slide_9.png").rename(folder / "slide_09-draft.png")
        run_cli("deck", self.root, "--out", out, success=False)
        self.assertEqual(hashlib.sha256(out.read_bytes()).digest(), original)


if __name__ == "__main__":
    unittest.main()
