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
        self.library = self.root / "模板库"
        self.env = dict(os.environ, HOME=temp.name, USERPROFILE=temp.name, TMPDIR=temp.name,
                        PROJECT_OFFICE_TEMPLATE_HOME=str(self.library))

    def invoke(self, *args, ok=True):
        result = subprocess.run([sys.executable, "-B", SCRIPT, *args], cwd=self.root,
                                env=self.env, capture_output=True, text=True, timeout=30)
        self.assertEqual(result.returncode == 0, ok, result.stderr)
        return result.stdout

    def make_word_template(self):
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
        return self.root / "new.dotx"

    def test_template_interop(self):
        self.make_word_template()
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
        self.assertEqual({row["key"] for row in detail["balances"]},
                         {"open", "partial", "urgentOpen", "urgentPartial", "soldOpen", "unsoldOpen"})
        for row in detail["ratios"] + detail["balances"]:
            with self.subTest(metric=row["key"]):
                for ref in ("key", "total", "closed"):
                    self.assertRegex(detail["fields"][row[ref]], r"[\u4e00-\u9fff]")
                self.assertEqual(detail["fields"][row["key"]], row["label"])
                self.assertEqual(detail["fieldTypes"][row["key"]], "computed")
                self.assertNotEqual(detail["fields"][row["closed"]], detail["fields"][row["total"]])
        for prefix, label in (("sold", "已售"), ("unsold", "未售")):
            for suffix in ("Closed", "Total"):
                self.assertIn(label, detail["fields"][prefix + suffix])
        self.assertIn("加急", detail["fields"]["urgentClosed"])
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

    def test_library_describes_saved_layout_and_columns_without_values(self):
        self.library.mkdir()
        self.invoke("preset", "new", "会议纪要", "minute.json")
        draft = self.root / "minute.json"
        item = json.loads(draft.read_bytes())
        item.update(layout="brief", grid="custom", headers=["材料", "数量", "型号"],
                    body="模拟会议内容", venue="模拟地点", rows=[["模拟材料", "15", "模拟型号"]])
        draft.write_text(json.dumps(item))
        template = self.library / "例会.模板.json"
        self.invoke("preset", "make", draft, template, "例会", "--wording", "--organization")
        before = template.read_bytes()
        info = json.loads(self.invoke("library", "inspect", "例会"))
        direct = json.loads(self.invoke("preset", "inspect", template))
        self.assertEqual(info["details"], direct["details"])
        self.assertEqual(info["options"], direct["options"])
        self.assertEqual(info["details"]["layout"], "纪要式")
        self.assertEqual(info["details"]["columns"], {"0": "材料", "1": "数量", "2": "型号"})
        self.assertNotIn("模拟", json.dumps(info, ensure_ascii=False))
        self.assertEqual(template.read_bytes(), before)
        self.invoke("library", "open", "例会", "copy.json")
        opened = json.loads((self.root / "copy.json").read_bytes())
        self.assertEqual(opened["headers"], item["headers"])
        self.assertEqual(opened["body"], item["body"])
        self.assertEqual(opened["venue"], item["venue"])
        self.assertEqual(opened["rows"], [["", "", ""]])

    def test_legacy_preset_cannot_write_and_word_still_works(self):
        self.library.mkdir()
        self.make_word_template().rename(self.library / "现场记录.dotx")
        self.invoke("preset", "new", "户内整改日报", "daily.json")
        self.invoke("preset", "make", "daily.json", self.library / "日报.模板.json", "日报")
        # Simulate the old command dispatch without downloading another engine.
        # It would write a draft if the adapter sent an unguarded open command.
        legacy = self.root / "legacy"
        (legacy / "src").mkdir(parents=True)
        (legacy / "src/engine.cjs").touch()
        scripts = legacy / "skills/work-contact-letter/scripts"
        scripts.mkdir(parents=True)
        (scripts / "preset.cjs").write_text("""
          const [action,source,out] = process.argv.slice(2);
          if (action === 'open') require('node:fs').writeFileSync(out, '{}');
          else process.exitCode = 1;
        """)
        origin = Path(self.env["PROJECT_OFFICE_LETTER_HOME"]) / "skills/work-contact-letter/scripts"
        (scripts / "word_template.py").write_bytes((origin / "word_template.py").read_bytes())
        self.env["PROJECT_OFFICE_LETTER_HOME"] = str(legacy)
        for mode, name in (("library", "日报"), ("preset", self.library / "日报.模板.json")):
            result = subprocess.run([sys.executable, "-B", SCRIPT, mode, "open", name, "wrong.json"],
                                    cwd=self.root, env=self.env, capture_output=True, text=True, timeout=30)
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("请更新文书助手", result.stderr)
            self.assertFalse((self.root / "wrong.json").exists())
        info = json.loads(self.invoke("library", "inspect", "现场记录"))
        self.assertEqual(info["details"]["fields"], {"编号": 2})

    def test_library_filters_and_fills_the_named_original(self):
        self.assertEqual(json.loads(self.invoke("library", "list")), [])
        self.assertFalse(self.library.exists())
        folder = self.library / "原稿模板"
        folder.mkdir(parents=True)
        self.assertEqual(json.loads(self.invoke("library", "list")), [])
        template = folder / "双联记录.dotx"
        self.make_word_template().rename(template)
        original = template.read_bytes()
        (folder / ".隐藏.dotx").write_bytes(original)
        (folder / "~$双联记录.dotx").write_bytes(original)
        (folder / "项目.草稿.json").write_text("{}")
        (folder / "已填.docx").write_text("")
        (folder / "链接.dotx").symlink_to(template)
        hidden = self.library / ".归档"
        hidden.mkdir()
        (hidden / "历史.dotx").write_bytes(original)
        outside = self.root / "其他目录"
        outside.mkdir()
        (outside / "外部.dotx").write_bytes(original)
        (self.library / "跨目录").symlink_to(outside, target_is_directory=True)
        expected = dict(name="双联记录", path="原稿模板/双联记录.dotx", type="word")
        self.assertEqual(json.loads(self.invoke("library", "list")), [expected])
        self.assertEqual(json.loads(self.invoke("library", "list", "原稿模板/双联")), [expected])
        self.assertEqual(json.loads(self.invoke("library", "list", "历史")), [])
        details = json.loads(self.invoke("library", "inspect", "双联"))
        self.assertEqual(details.pop("details")["fields"], {"编号": 2})
        self.assertEqual(details, expected)
        for query in ("../其他目录/外部.dotx", "跨目录/外部", "链接", ".归档/历史", str(template)):
            with self.subTest(query=query):
                self.invoke("library", "inspect", query, ok=False)
        (self.root / "values.json").write_text(json.dumps({"编号": "00123"}))
        out = self.root / "当次填报.docx"
        args = ("library", "fill", "双联记录.dotx", "--values", "values.json", "--out", out)
        self.invoke(*args)
        with ZipFile(out) as z:
            text = "".join(ET.fromstring(z.read("word/document.xml")).itertext())
        self.assertEqual(text.count("00123"), 2)
        self.assertNotIn("{{", text)
        already = out.read_bytes()
        (self.root / "values.json").write_text(json.dumps({"编号": "99999"}))
        self.invoke(*args, ok=False)
        self.assertEqual(out.read_bytes(), already)
        self.assertEqual(template.read_bytes(), original)

    def test_library_work_letter_preserves_legacy_type(self):
        self.library.mkdir()
        self.invoke("preset", "new", "工作联系函", "draft.json")
        self.invoke("preset", "make", "draft.json", self.library / "联系函.模板.json", "联系函")
        info = json.loads(self.invoke("library", "inspect", "联系函"))
        self.assertEqual(info["details"]["name"], "工作联系函")
        self.invoke("library", "open", "./联系函", "new.json")
        self.assertEqual(json.loads((self.root / "new.json").read_text())["version"], 1)
        self.env["PROJECT_OFFICE_TEMPLATE_HOME"] = "模板库"
        self.invoke("library", "list", ok=False)

    def test_library_project_selection_and_fresh_daily_figures(self):
        self.invoke("preset", "new", "户内整改日报", "base.json")
        record = json.loads((self.root / "base.json").read_text())
        for project, trade in (("甲区", "门窗"), ("乙区", "消防")):
            folder = self.library / project
            folder.mkdir(parents=True)
            record["daily"].update(project=project, total="12", closed="3", soldTotal="10",
                                   soldClosed="2", unsoldTotal="2", unsoldClosed="1",
                                   workRates=[dict(company=project+"单位", trade=trade, total="12", closed="3")])
            (self.root / "today.json").write_text(json.dumps(record))
            self.invoke("preset", "make", "today.json", folder / "日报.模板.json", "日报", "--organization")
        rows = json.loads(self.invoke("library", "list", "日报"))
        self.assertEqual({r["path"] for r in rows}, {"甲区/日报.模板.json", "乙区/日报.模板.json"})
        self.assertEqual({r["type"] for r in rows}, {"preset"})
        for name in ("日报", "日报.模板.json", "日", "丙区/日报"):
            with self.subTest(name=name):
                self.invoke("library", "open", name, "wrong.json", ok=False)
                self.assertFalse((self.root / "wrong.json").exists())
        info = json.loads(self.invoke("library", "inspect", "甲区/日报"))
        self.assertEqual(info["details"]["name"], "户内整改日报")
        self.assertTrue(info["options"]["organization"])
        self.assertNotIn("甲区单位", json.dumps(info, ensure_ascii=False))
        for project, trade in (("甲区", "门窗"), ("乙区", "消防")):
            template = self.library / project / "日报.模板.json"
            original = template.read_bytes()
            target = self.root / (project+"新稿.json")
            self.invoke("library", "open", project+"/日报.模板.json", target)
            fresh = json.loads(target.read_text())["daily"]
            self.assertEqual(fresh["project"], project)
            self.assertEqual(fresh["workRates"], [dict(company=project+"单位", trade=trade, total="", closed="")])
            for key in ("total", "closed", "rate", "open", "soldTotal", "soldClosed", "soldRate",
                        "unsoldTotal", "unsoldClosed", "unsoldRate"):
                self.assertIn(fresh.get(key), (None, ""), key)
            self.invoke("library", "open", project+"/日报", template, ok=False)
            self.assertEqual(template.read_bytes(), original)
        # Without explicit reuse of the organization, neither a project name
        # nor a contractor should cross over to another project.
        self.invoke("preset", "make", "today.json", self.library / "通用.模板.json", "通用")
        self.invoke("library", "open", "通用", "shared.json")
        shared = json.loads((self.root / "shared.json").read_text())["daily"]
        self.assertEqual(shared["project"], "")
        self.assertEqual(shared["workRates"], [dict(company="", trade="消防", total="", closed="")])
