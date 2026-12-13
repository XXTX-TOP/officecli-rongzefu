"""Regression tests through the public project commands, using isolated sample projects."""

import csv
import hashlib
import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from PIL import Image
from pptx import Presentation
from pptx.enum.chart import XL_MARKER_STYLE
from test_cli import run_cli


class ProjectTests(unittest.TestCase):
    def setUp(self):
        scratch = tempfile.TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.root = Path(scratch.name)
        self.data = self.root / "data.json"
        self.data.write_text('{"period":"第一期"}')
        self.profile = self.root / ".office-project.json"

    def register(self, templates):
        run_cli(
            "project", "init", "--dir", self.root, "--name", "甲项目", "--alias", "甲区"
        )
        profile = json.loads(self.profile.read_text())
        profile["templates"] = templates
        profile["defaults"] = {"period": "默认期间"}
        self.profile.write_text(json.dumps(profile))

    def render(self, key, out, success=True):
        return run_cli(
            "project", "render", key, "--data", self.data, "--out", out, success=success
        )

    def test_project_selection_and_safe_initialization(self):
        self.assertIsNone(
            run_cli("project", "show", "--dir", self.root)["data"]["profile"]
        )
        self.register({})
        child = self.root / "嵌套"
        child.mkdir()
        self.assertEqual(
            run_cli("project", "show", "--dir", child)["data"]["settings"]["aliases"],
            ["甲区"],
        )
        run_cli("project", "init", "--dir", child, "--name", "乙项目")
        run_cli("project", "init", "--dir", child, "--name", "覆盖", success=False)
        self.assertEqual(
            run_cli("project", "show", "--dir", child)["data"]["settings"]["name"],
            "乙项目",
        )

    def test_word_template_keeps_runs_and_original(self):
        template, out = self.root / "信纸.docx", self.root / "函件.docx"
        run_cli("create", template)
        with zipfile.ZipFile(template) as pkg:
            parts = {n: pkg.read(n) for n in pkg.namelist()}
        paragraph = (
            b"<w:p><w:r><w:t>{{project.</w:t></w:r>"
            b"<w:r><w:rPr><w:b/></w:rPr><w:t>name}} end</w:t></w:r></w:p>"
        )
        self.assertIn(b"<w:body>", parts["word/document.xml"])
        parts["word/document.xml"] = parts["word/document.xml"].replace(
            b"<w:body>", b"<w:body>" + paragraph, 1
        )
        with zipfile.ZipFile(template, "w", zipfile.ZIP_DEFLATED) as pkg:
            for name, payload in parts.items():
                pkg.writestr(name, payload)
        digest = hashlib.sha256(template.read_bytes()).digest()
        self.register({"函": template.name})
        self.render("函", out)
        with zipfile.ZipFile(out) as pkg:
            xml = pkg.read("word/document.xml").decode()
        self.assertIn("甲项目", xml)
        self.assertIn(" end", xml)
        self.assertIn("<w:b", xml)
        self.assertNotIn("{{", xml)
        self.assertEqual(digest, hashlib.sha256(template.read_bytes()).digest())

    def test_read_only_word_check_keeps_zip_metadata_and_line_breaks(self):
        doc = self.root / "待复核.docx"
        run_cli("create", doc)
        with zipfile.ZipFile(doc) as pkg:
            parts = {n: pkg.read(n) for n in pkg.namelist()}
        parts["word/document.xml"] = parts["word/document.xml"].replace(
            b"<w:body>", b"<w:body><w:p><w:r><w:br /><w:tab /></w:r></w:p>", 1
        )
        with zipfile.ZipFile(doc, "w") as pkg:
            for name, payload in parts.items():
                entry = zipfile.ZipInfo(name)
                entry.create_system = 0
                pkg.writestr(entry, payload)
        before = hashlib.sha256(doc.read_bytes()).hexdigest(), doc.stat().st_mtime_ns
        run_cli("project", "check", doc)
        self.assertEqual(before, (hashlib.sha256(doc.read_bytes()).hexdigest(), doc.stat().st_mtime_ns))

    def test_review_reports_unsupported_xml_encoding_without_rewriting_it(self):
        doc = self.root / "编码.docx"
        run_cli("create", doc)
        with zipfile.ZipFile(doc) as pkg:
            parts = {n: pkg.read(n) for n in pkg.namelist()}
        manifest = parts["[Content_Types].xml"]
        self.assertIn(b"?>", manifest)
        parts["[Content_Types].xml"] = (
            b'<?xml version="1.0" encoding="ascii"?>' + manifest.split(b"?>", 1)[1]
        )
        with zipfile.ZipFile(doc, "w") as pkg:
            for name, payload in parts.items():
                pkg.writestr(name, payload)
        before = doc.read_bytes()
        run_cli("project", "check", doc, success=False)
        self.assertEqual(before, doc.read_bytes())

    def test_excel_template_review_and_failed_output(self):
        template, out = self.root / "模板.xlsx", self.root / "成品.xlsx"
        book = Workbook()
        book.active.append(["{{project.name}}", "{{period}}", "=1+2"])
        book.active["A2"] = CellRichText(
            TextBlock(InlineFont(b=True), "{{pro"), "ject.name}}后缀"
        )
        book.save(template)
        self.register({"表": template.name})
        self.render("表", out)
        reopened = load_workbook(out, rich_text=True)
        rich = reopened.active["A2"].value
        self.assertEqual(str(rich), "甲项目后缀")
        self.assertTrue(rich[0].font.b)
        row = next(reopened.active.values)
        self.assertEqual(row, ("甲项目", "第一期", "=1+2"))
        sheet = run_cli("project", "check", out)["data"]["details"]["worksheets"][0]
        self.assertEqual(sheet["missingCachedResult"], ["C1"])
        self.render("表", out, success=False)
        book.active["D1"] = "#REF!"
        book.active["E1"] = "{{missing}}"
        book.save(template)
        issues = run_cli("project", "check", template, success=False)["data"]["issues"]
        self.assertTrue(any("D1" in x and "#REF!" in x for x in issues))
        self.assertTrue(any("E1" in x and "missing" in x for x in issues))
        failed = self.root / "应当不存在.xlsx"
        self.render("表", failed, success=False)
        self.assertFalse(failed.exists())

    def test_grouped_photo_ledger(self):
        self.register({})
        Image.new("RGB", (50, 30), "blue").save(self.root / "图.png")
        csvfile = self.root / "明细.csv"
        with csvfile.open("w", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerows(
                [
                    ["编号", "分组", "照片", "原文"],
                    ["001", "A/B", "图.png", "=文本"],
                    ["002", "A:B", "", "多行\n说明"],
                ]
            )
        out = self.root / "台账.xlsx"
        run_cli(
            "project",
            "ledger",
            csvfile,
            "--group",
            "分组",
            "--photo-column",
            "照片",
            "--out",
            out,
        )
        report = run_cli("project", "check", out)["data"]
        self.assertEqual(report["project"], "甲项目")
        sheets = report["details"]["worksheets"]
        self.assertEqual(len(sheets), 3)
        self.assertTrue(all(s["hasFilter"] for s in sheets))
        self.assertEqual(
            [[(p["row"], p["column"]) for p in s["pictures"]] for s in sheets],
            [[(2, 6)], [(2, 6)], []],
        )
        book = load_workbook(out)
        self.assertEqual(book.active["B2"].value, "001")
        self.assertEqual(book.active["E2"].data_type, "s")
        self.assertEqual(book.worksheets[2]["A2"].value, 3)
        self.assertEqual(book.properties.title, "甲项目")
        self.assertEqual(book.active.freeze_panes, "B2")
        self.assertEqual(len(book.active.tables), 1)
        failed = self.root / "missing-photo.xlsx"
        (self.root / "图.png").unlink()
        result = run_cli(
            "project",
            "ledger",
            csvfile,
            "--photo-column",
            "照片",
            "--out",
            failed,
            success=False,
        )
        self.assertIn("图.png", json.dumps(result, ensure_ascii=False))
        self.assertFalse(failed.exists())

    def test_ppt_native_chart_and_template_table(self):
        template, output = self.root / "模板.pptx", self.root / "汇报.pptx"
        spec = {
            "slides": [
                {
                    "title": "{{project.name}}",
                    "table": [["期间"], ["{{period}}"]],
                    "notes": "为{{project.name}}汇报",
                },
                {
                    "title": "趋势",
                    "chart": {
                        "type": "line",
                        "categories": ["一月", "二月"],
                        "series": [{"name": "已验", "values": [3, None]}],
                    },
                },
            ]
        }
        source = self.root / "提纲.json"
        source.write_text(json.dumps(spec))
        run_cli("deck", source, "--out", template)
        self.register({"汇报": template.name})
        self.render("汇报", output)
        deck = Presentation(output)
        self.assertEqual(deck.slides[0].shapes[-1].table.cell(1, 0).text, "第一期")
        self.assertEqual(
            deck.slides[0].notes_slide.notes_text_frame.text, "为甲项目汇报"
        )
        self.assertEqual(
            tuple(deck.slides[1].shapes[-1].chart.series[0].values), (3, None)
        )
        self.assertEqual(
            deck.slides[1].shapes[-1].chart.series[0].marker.style,
            XL_MARKER_STYLE.CIRCLE,
        )
        with zipfile.ZipFile(output) as pkg:
            self.assertTrue(
                any(
                    n.startswith("ppt/embeddings/") and n.endswith(".xlsx")
                    for n in pkg.namelist()
                )
            )
        pages = run_cli("project", "check", output)["data"]["details"]["slides"]
        self.assertTrue(pages[0]["hasNotes"])
        self.assertEqual(pages[0]["tables"], 1)
        self.assertEqual(pages[1]["charts"], 1)
        spec["slides"][1]["chart"]["series"][0]["values"] = [1]
        source.write_text(json.dumps(spec))
        run_cli("deck", source, "--out", self.root / "错误.pptx", success=False)


if __name__ == "__main__":
    unittest.main()
