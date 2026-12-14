"""Run the plugin against the pinned letter engine using disposable synthetic records."""
from pathlib import Path
import json
import os
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

SCRIPT = Path(__file__).resolve().parents[2] / "plugins/project-office/skills/project-office/scripts/templates.py"
HOSTED = os.getenv("GITHUB_ACTIONS") == "true" and os.getenv("RUNNER_ENVIRONMENT") == "github-hosted"


@unittest.skipUnless(HOSTED, "仅在 GitHub 托管运行器批量验证。")
class TemplateTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def invoke(self, *args, ok=True):
        result = subprocess.run([sys.executable, "-B", SCRIPT, *args], cwd=self.root, capture_output=True, text=True)
        self.assertEqual(result.returncode == 0, ok, result.stderr)
        return result.stdout

    def test_template_interop(self):
        source = self.root / "现场记录.docx"
        with ZipFile(source, "x", ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
              <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>""")
            z.writestr("_rels/.rels", """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""")
            z.writestr("word/document.xml", """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
              <w:p><w:r><w:t>编号：演示</w:t></w:r><w:r><w:t>编号</w:t></w:r></w:p>
              <w:p><w:r><w:t>回执：演示编号</w:t></w:r></w:p><w:sectPr/></w:body></w:document>""")
        old = source.read_bytes()
        suggested = json.loads(self.invoke("word", "inspect", source, "--suggest"))
        self.assertEqual(suggested["suggestions"], [])
        rules = [{"name": "编号", "find": "演示编号", "all": True}]
        (self.root/"map.json").write_text(json.dumps(rules))
        result = self.invoke("word", "make", source, "--map", "map.json", "--out", "new.dotx")
        self.assertTrue(json.loads(result)["verified"])
        self.assertEqual(json.loads(self.invoke("word", "inspect", "new.dotx"))["fields"], {"编号": 2})
        self.assertEqual(source.read_bytes(), old)
        (self.root/"values.json").write_text(json.dumps({"编号": "00056"}))
        args = ("word", "fill", "new.dotx", "--values", "values.json", "--out", "copy.docx")
        self.invoke(*args)
        self.invoke(*args, ok=False)
        with ZipFile(self.root/"copy.docx") as z:
            data = "".join(ET.fromstring(z.read("word/document.xml")).itertext())
            self.assertEqual(data.count("00056"), 2)
            self.assertNotIn("演示编号", data)
            self.assertNotIn("{{", data)

    def test_preset_uses_same_typed_defaults_as_desktop(self):
        names = json.loads(self.invoke("preset", "list"))
        for kind in ("工作联系函", "电梯保养通知",
                     "工作日报", "人员分工", "会议纪要", "户内整改日报", "考核单", "工程维改工作报告"):
            self.assertIn(kind, names)
        detail = json.loads(self.invoke("preset", "describe", "户内整改日报"))
        self.assertEqual({row["key"] for row in detail["ratios"]},
                         {"rate", "urgentRate", "urgentHomeRate", "soldRate", "unsoldRate"})
        self.invoke("preset", "new", "户内整改日报", "base.json")
        original = json.loads((self.root/"base.json").read_text())
        original["daily"].update(project="合成项目", total="23", closed="5",
                                 workRates=[dict(company="模拟单位", trade="门窗", total="23", closed="5")])
        (self.root/"run.json").write_text(json.dumps(original))
        self.invoke("preset", "make", "run.json", "项目.模板.json", "门窗日报", "--organization")
        self.invoke("preset", "open", "项目.模板.json", "next.json")
        doc = json.loads((self.root/"next.json").read_text())
        self.assertEqual(doc["daily"]["workRates"], [dict(company="模拟单位", trade="门窗", total="", closed="")])
        self.assertEqual(doc["daily"]["project"], "合成项目")
        self.assertFalse(doc["daily"]["total"] or doc["daily"]["closed"] or doc["daily"]["rate"])
        self.invoke("preset", "new", "不存在的文种", "wrong.json", ok=False)
        self.assertFalse((self.root/"wrong.json").exists())
