"""Isolated synthetic installations, without fetching older releases or reading personal files."""
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

SCRIPTS = Path(__file__).resolve().parents[2] / "plugins/project-office/skills/project-office/scripts"
HOSTED = os.getenv("GITHUB_ACTIONS") == "true" and os.getenv("RUNNER_ENVIRONMENT") == "github-hosted"


@unittest.skipUnless(HOSTED, "仅在 GitHub 托管运行器验证模拟安装目录。")
class EngineTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.home = self.root / "engine"
        self.scripts = self.home / "skills/work-contact-letter/scripts"
        self.env = dict(os.environ, HOME=temp.name, USERPROFILE=temp.name, TMPDIR=temp.name,
                        PROJECT_OFFICE_LETTER_HOME=str(self.home),
                        PROJECT_OFFICE_STATE_DIR=str(self.root / "state"))
        self.put(self.home / "src/engine.cjs", "require('node:fs').writeFileSync('rendered', '1')")
        self.put(self.root / "data.json", '{"format":"project-document/v1","kind":"会议纪要","embed":false}')

    @staticmethod
    def put(path, contents=""):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(contents, encoding="utf-8")

    def manifest(self, version, name="work-contact-letter"):
        self.put(self.home / ".codex-plugin/plugin.json", json.dumps(dict(name=name, version=version)))

    def invoke(self, *args, ok=True, tool="letter.py"):
        result = subprocess.run([sys.executable, "-B", SCRIPTS / tool, *args], cwd=self.root,
                                env=self.env, capture_output=True, text=True, timeout=25)
        self.assertEqual(result.returncode == 0, ok, result.stderr + result.stdout)
        return result.stdout if ok else result.stderr

    def test_source_named_engine_never_uses_parent_scripts_or_draft_directory(self):
        self.put(self.root / "scripts/verify.py", 'print("会议纪要")')
        self.put(self.root / "scripts/preset.cjs", "console.log('[\"工作联系函\"]')")
        info = json.loads(self.invoke("--engine-info"))
        self.assertIsNone(info["version"])
        self.assertFalse(info["verifierFile"] or info["presetLibrary"])
        self.assertIn("配套复核", self.invoke("--data", "data.json", "--out", "out.docx", ok=False))
        self.assertFalse((self.root / "rendered").exists())
        self.assertFalse((self.root / "out.docx").exists())
        self.env["PROJECT_OFFICE_LETTER_HOME"] = "engine"
        self.assertIn("绝对目录", self.invoke("--engine-info", ok=False))

    def test_nonlocal_script_and_mismatched_manifest_are_rejected(self):
        self.manifest("1.6.9", "another-product")
        self.assertIn("名称和版本", self.invoke("--engine-info", ok=False))
        self.manifest("1.6.9")
        self.put(self.root / "foreign.py")
        self.scripts.mkdir(parents=True)
        (self.scripts / "verify.py").symlink_to(self.root / "foreign.py")
        self.assertIn("安装目录以外", self.invoke("--engine-info", ok=False))

    def test_unconfigured_uses_standalone_tool_but_ignores_working_directory(self):
        del self.env["PROJECT_OFFICE_LETTER_HOME"]
        self.put(self.root / "src/engine.cjs")
        self.assertIn("找不到", self.invoke("--engine-info", ok=False))
        skill = self.root / ".agents/skills/work-contact-letter"
        self.put(skill / "engine/src/engine.cjs")
        self.put(skill / "scripts/verify.py")
        self.put(skill / "scripts/word_template.py")
        info = json.loads(self.invoke("--engine-info"))
        self.assertEqual((info["origin"], info["layout"]), ("portable", "portable"))
        self.assertTrue(info["verifierFile"] and info["wordTemplateFile"])
        self.assertIsNone(info["version"])
        self.env["PROJECT_OFFICE_LETTER_HOME"] = str(skill / "engine")
        self.assertEqual(json.loads(self.invoke("--engine-info"))["layout"], "portable")

    def test_complete_portable_plugin_uses_only_its_own_assets(self):
        self.home = self.root / "离线插件"
        self.env["PROJECT_OFFICE_LETTER_HOME"] = str(self.home)
        skill = self.home / "skills/work-contact-letter"
        self.manifest("1.6.9")
        self.put(skill / "engine/src/engine.cjs")
        self.put(skill / "scripts/preset.cjs", "console.log(JSON.stringify(['工作联系函']))")
        self.assertFalse(json.loads(self.invoke("--engine-info"))["presetLibrary"])
        self.put(skill / "engine/src/template-preset.js")
        info = json.loads(self.invoke("--engine-info"))
        self.assertEqual((info["layout"], info["version"]), ("portable", "1.6.9"))
        self.assertTrue(info["presetLibrary"])

    def test_guarded_probe_checks_both_version_and_actual_command(self):
        self.manifest("1.6.7")
        self.put(self.scripts / "word_template.py", "print('word')")
        self.put(self.scripts / "preset.cjs", """
            if (process.argv.slice(2).join(' ') !== '--require-library list') process.exit(2);
            console.log(JSON.stringify(['工作联系函']));
        """)
        self.assertFalse(json.loads(self.invoke("--engine-info"))["presetLibrary"])
        self.assertEqual(self.invoke("word", "inspect", "unused", tool="templates.py").strip(), "word")
        self.manifest("1.6.10")
        self.assertTrue(json.loads(self.invoke("--engine-info"))["presetLibrary"])
        self.put(self.scripts / "preset.cjs", "process.exit(1)")
        self.assertFalse(json.loads(self.invoke("--engine-info"))["presetLibrary"])
        self.put(self.scripts.parent / "engine/src/template-preset.js")
        self.assertIn("混装", self.invoke("preset", "list", ok=False, tool="templates.py"))

    def test_new_format_or_incomplete_installation_stops_before_render(self):
        self.put(self.root / "data.json", '{"format":"project-document/v2"}')
        args = ("--data", "data.json", "--out", "out.docx")
        self.assertIn("草稿格式", self.invoke(*args, ok=False))
        self.put(self.root / "data.json", '{"subject":"示例","to":"示例","body":"示例"}')
        self.put(self.home / "src/paired-output.cjs")
        self.assertIn("配套复核", self.invoke(*args, ok=False))
        self.assertFalse((self.root / "rendered").exists())

    def test_unrelated_but_internally_paired_letter_is_not_published(self):
        self.put(self.root / "data.json", '{"subject":"示例","to":"示例","body":"今天"}')
        self.put(self.scripts / "verify.py", "print('A-001')")
        self.put(self.home / "src/engine.cjs", """
            const fs = require('node:fs'), dir = process.argv[2];
            const doc = JSON.parse(fs.readFileSync(0, 'utf8'));
            fs.writeFileSync(dir + '/draft.json', JSON.stringify({...doc, version:1, body:'昨天'}));
            fs.writeFileSync(dir + '/letter.docx', 'synthetic');
            console.log(JSON.stringify({number:'A-001'}));
        """)
        self.assertIn("正文", self.invoke("--data", "data.json", "--out", "out.docx", ok=False))
        self.assertFalse((self.root / "out.docx").exists() or (self.root / "out.草稿.json").exists())
