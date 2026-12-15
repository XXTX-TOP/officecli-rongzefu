"""Test the real local editor checkout if installed, without writing personal review history."""
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from xml.etree import ElementTree as ET
from zipfile import ZipFile

SCRIPT = Path(__file__).resolve().parents[2] / "plugins/project-office/skills/project-office/scripts/letter.py"
ENGINE = Path(os.environ.get("PROJECT_OFFICE_LETTER_HOME", Path.home() / "Documents/letter-assistant"))


@unittest.skipUnless((ENGINE / "src/engine.cjs").is_file() and shutil.which("officecli"), "private engine and OfficeCLI required")
class LetterTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.directory = Path(temp.name)
        self.word = self.directory / "函件.docx"
        self.draft = self.directory / "函件.草稿.json"
        self.fields = dict(to="示例单位", subject="现场复核", body="请书面反馈。", date="2026-12-13",
                           numberYear="2025", seq="12", embed=False)

    def render(self, *args, success=True, **settings):
        source = self.directory / "fields.json"
        source.write_text(json.dumps(self.fields), encoding="utf-8")
        result = subprocess.run(
            [sys.executable, "-B", SCRIPT, "--data", source, "--out", self.word, *args],
            env=dict(os.environ, PROJECT_OFFICE_STATE_DIR=str(self.directory / "state"), OFFICECLI_SKIP_UPDATE="1", **settings),
            capture_output=True, text=True, timeout=40)
        self.assertEqual(result.returncode == 0, success, result.stderr + result.stdout)
        return result.stdout

    def test_number_date_and_no_overwrite(self):
        report = self.render()
        receipt = json.loads(report.splitlines()[0])
        self.assertTrue(receipt["reviewPassed"])
        self.assertEqual(receipt["verificationMode"], "engine")
        self.assertTrue(receipt["pairVerified"])
        self.assertIn("2025-12-012", report)
        if os.name == "posix":
            self.assertEqual(self.draft.stat().st_mode & 0o077, 0)
            self.assertEqual(self.word.stat().st_mode & 0o077, 0)
        with ZipFile(self.word) as z:
            body = z.read("word/document.xml").decode()
            self.assertIn("2026.12.13", body)
            self.assertIn("word/media/color.svg", z.namelist())
            self.assertEqual(sum(p.startswith("word/media/") and not p.endswith(".svg") for p in z.namelist()), 1)
            self.assertIn("2026年12月13日", body)
        original = self.draft.read_bytes()
        self.assertEqual(json.loads(original)["seq"], "012")
        self.fields["to"] = "第二家单位"
        self.render(success=False)
        self.assertEqual(original, self.draft.read_bytes())

    def test_missing_officecli_reports_unreviewed_pair(self):
        output = self.render(success=False, OFFICECLI=str(self.directory / "missing-officecli"))
        receipt = json.loads(output.splitlines()[0])
        self.assertTrue(receipt["pairVerified"])
        self.assertFalse(receipt["reviewPassed"])
        self.assertTrue(self.word.is_file() and self.draft.is_file())

    def test_changed_draft_during_review_never_reports_success(self):
        reviewer = self.directory / "officecli"
        reviewer.write_text("""#!/usr/bin/env python3
import json, os
from pathlib import Path
draft = Path(os.environ["TEST_DRAFT"])
before = draft.stat()
draft.write_bytes(draft.read_bytes().replace(b'"012"', b'"099"'))
os.utime(draft, ns=(before.st_atime_ns, before.st_mtime_ns))
print(json.dumps(dict(success=True, data=dict(issues=[], details={}))))
""", encoding="utf-8")
        reviewer.chmod(0o700)
        result = self.render(success=False, OFFICECLI=str(reviewer), TEST_DRAFT=str(self.draft))
        self.assertNotIn("reviewPassed", result)
        self.assertEqual(json.loads(self.draft.read_text())["seq"], "099")
        self.assertTrue(self.word.is_file())

    def test_monthly_elevator_order_and_vector_fallback(self):
        self.fields = dict(format="project-document/v1", kind="电梯月度维保安排表", embed=False,
                           sheet=dict(headline="电梯维保进行中", year="2026", month="12",
                                      company="示例维保单位", scope="示例区域", issuer="示例服务中心",
                                      day="2026-11-25", access="通行安排待核。",
                                      entries=[dict(area="示例楼栋 2 台", days="28,14", workers="示例人员")]))
        self.render()
        with ZipFile(self.word) as z:
            for name in ("word/media/paper.svg", "word/media/image1.png"):
                self.assertIn(name, z.namelist())
            visible = "".join(ET.fromstring(z.read("word/document.xml")).itertext())
            self.assertLess(visible.index("12月14日"), visible.index("12月28日"))
            self.assertIn("第二次维保", visible)

    def test_missing_recipient_and_invalid_date(self):
        for field, invalid in [("to",""),("date","2025-02-29"),("numberMonth","13")]:
            with self.subTest(field=field):
                old = self.fields.get(field, "")
                self.fields[field] = invalid
                self.render(success=False)
                self.assertFalse(self.word.exists() or self.draft.exists())
                self.fields[field] = old

    @unittest.skipUnless((ENGINE / "src/daily.js").is_file(), "letter-assistant 1.5.0 required")
    def test_daily_rate_from_verified_counts_not_receipts(self):
        self.fields = dict(
            format="project-document/v1", kind="户内整改日报", embed=False,
            daily=dict(project="示例一期", month="2", day="29", total="3", closed="1", rate="90%",
                       soldTotal="1", soldClosed="0", unsoldTotal="2", unsoldClosed="1",
                       returned="12", urgentClosed="1", waiting="0", firms=[dict(name="示例单位")]),
        )
        result = self.render()
        self.assertIn("33.33%", result)
        receipt = json.loads(result.splitlines()[0])
        self.assertEqual(receipt["open"], "2")
        self.assertEqual((receipt["soldOpen"], receipt["unsoldOpen"]), ("1", "1"))
        saved = json.loads(self.draft.read_text())
        for key in ("rate", "open", "partial", "urgentOpen", "urgentPartial", "soldOpen", "unsoldOpen",
                    "urgentRate", "urgentHomeRate", "soldRate", "unsoldRate"):
            self.assertEqual(receipt[key], saved["daily"][key], key)
        self.assertEqual(saved["daily"]["rate"], "33.33%")
        self.assertEqual(saved["date"], "")
        with ZipFile(self.word) as z:
            text = "".join(ET.fromstring(z.read("word/document.xml")).itertext())
            self.assertIn("示例一期｜2月29日户内整改进度汇报", text)
            self.assertIn("销项率33.33%", text)
            self.assertNotIn("90%", text)
            self.assertIn("已返单待复查0条", text)
            self.assertIn("现场复查____条", text)
            self.assertIn("施工单位：示例单位", text)
            self.assertIn("六、下一步安排", text)

    @unittest.skipUnless((ENGINE / "src/resident.js").is_file(), "letter-assistant 1.6.0 required")
    def test_notice_dates_issuer_and_no_unverified_commitment(self):
        self.fields = dict(format="project-document/v1", kind="电梯保养通知", embed=False,
                           sheet=dict(issued="2020-03-10", workDate="2020-03-12", place="示例项目一栋",
                                      issuer="示例客户服务中心", reserve="pending"))
        self.render()
        with ZipFile(self.word) as z:
            contents = "".join(ET.fromstring(z.read("word/document.xml")).itertext())
            self.assertIn("示例项目一栋", contents)
            self.assertIn("2020年3月12日", contents)
            self.assertIn("示例客户服务中心2020年3月10日", contents)
            self.assertNotIn("每单元保留一部", contents)

    @unittest.skipUnless((ENGINE / "src/forms.js").is_file(), "letter-assistant 1.6.0 required")
    def test_incident_with_photo_preserves_evidence_and_blank_conclusion(self):
        from PIL import Image
        photo = self.directory / "现场照片.png"
        Image.new("RGB", (72, 48), "grey").save(photo)
        self.fields = dict(format="project-document/v1", kind="突发事件处理记录表", embed=False,
                           sheet=dict(day="2020-03-01", time="16:00", place="示例区域", summary="待复核情况"))
        self.render("--sheet-photo", photo)
        saved = json.loads(self.draft.read_text())
        self.assertEqual(saved["sheet"]["conclusion"], "")
        self.assertEqual(len(saved["sheet"]["photos"]), 1)
        with ZipFile(self.word) as z:
            self.assertIn(photo.read_bytes(), [z.read(p) for p in z.namelist() if p.startswith("word/media/")])
            self.assertIn("RC-ZW-12", z.read("word/header1.xml").decode())

    @unittest.skipUnless((ENGINE / "src/contract.js").is_file(), "letter-assistant 1.6.0 required")
    def test_contract_does_not_publish_invalid_payment(self):
        self.fields = dict(format="project-document/v1", kind="项目合同", embed=False,
                           contract=dict(type="pump", job="示例工程", gross="12000", tax="3",
                                         firstRate="30", paidTo="20"))
        self.render(success=False)
        self.assertFalse(self.word.exists() or self.draft.exists())
        self.fields["contract"]["paidTo"] = "95"
        self.render()
        with ZipFile(self.word) as z:
            text = "".join(ET.fromstring(z.read("word/document.xml")).itertext())
            self.assertIn("11650.49", text)
            self.assertIn("600.00", text)

    @unittest.skipUnless((ENGINE / "src/marks.js").is_file(), "letter-assistant 1.6.0 required")
    def test_font_verifier_and_selected_range(self):
        self.fields.update(typography={"body": "fang"}, marks={"body": [[1, 3, 3, "FF0000"]]})
        self.render()
        w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        with ZipFile(self.word) as z:
            runs = ET.fromstring(z.read("word/document.xml")).iter(w+"r")
            selected = [r for r in runs if r.find(f'{w}rPr/{w}color[@{w}val="FF0000"]') is not None]
            self.assertEqual(["".join(r.itertext()) for r in selected], ["书面"])
            self.assertTrue(all(selected[0].find(w+"rPr/"+w+name) is not None for name in ("b", "u")))

    def request_fields(self):
        return dict(
            format="project-document/v1", kind="项目请示", title="关于示例园区采购固定资产的请示",
            to="分公司领导", issuer="示例物业有限公司", dept="示例分公司",
            body="为满足现场工作需要，拟采购周转设备。", date="2024-02-29",
            request=dict(project="示例园区", category="固定资产采购", year="2023", serial="7",
                         terms="采购明细及费用请核实。", decision="请审定采购方案。"),
            embed=False,
        )

    def test_request_header_signature_and_no_footer(self):
        self.fields = self.request_fields()
        report = self.render()
        self.assertIn("示例分公司示例园区[2023]007号", report)
        self.assertIn("项目请示", report)
        self.assertEqual(json.loads(self.draft.read_text())["request"]["decision"], "请审定采购方案。")
        w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        with ZipFile(self.word) as z:
            self.assertNotIn("word/footer1.xml", z.namelist())
            self.assertIn("示例分公司示例园区[2023]007号", z.read("word/header1.xml").decode())
            root = ET.fromstring(z.read("word/document.xml"))
            sign = list(root.iter(w+"p"))[-1]
            self.assertEqual(sign.find(".//"+w+"jc").get(w+"val"), "center")
            self.assertEqual(len(list(sign.iter(w+"br"))), 3)
            self.assertEqual("".join(sign.itertext()), "示例物业有限公司示例分公司示例园区客户服务中心2024年2月29日")

    def test_request_a4_undated_template_and_no_assigned_serial(self):
        self.fields = self.request_fields()
        self.fields.update(date="", branding=False)
        self.fields["request"].update(paper="a4", serial="", year="")
        before = date.today()
        self.render()
        saved = json.loads(self.draft.read_text())
        self.assertIn(saved["date"], {before.isoformat(), date.today().isoformat()})
        self.assertEqual(saved["request"]["serial"], "")
        with ZipFile(self.word) as z:
            self.assertIn("[" + saved["date"][:4] + "]___号", z.read("word/header1.xml").decode())
            self.assertIn('w:w="11906"', z.read("word/document.xml").decode())
            self.assertFalse(any(n.startswith("word/media/") for n in z.namelist()))

    def test_incomplete_request_or_contact_photos_do_not_publish(self):
        self.fields = self.request_fields()
        self.fields["request"]["decision"] = ""
        self.render(success=False)
        self.assertFalse(self.word.exists() or self.draft.exists())
        self.fields = self.request_fields()
        self.render("--photo", "1", "missing.png", success=False)
        self.assertFalse(self.word.exists() or self.draft.exists())

    def test_issue_with_photo(self):
        try:
            from PIL import Image
        except ImportError:
            self.skipTest("Pillow required for photo input")
        pic = self.directory / "图.png"
        Image.new("RGB", (48,32), "grey").save(pic)
        self.fields["blocks"] = [dict(kind="point",problem="示例问题",advice="请复核")]
        self.render("--photo", "1", pic)
        with ZipFile(self.word) as z:
            self.assertIn(pic.read_bytes(), [z.read(p) for p in z.namelist() if p.startswith("word/media/")])
        self.assertEqual(json.loads(self.draft.read_text())["blocks"][0]["pics"][0]["w"],48)
