"""Test the real local editor checkout if installed, without writing personal review history."""
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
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

    def render(self, *args, success=True):
        source = self.directory / "fields.json"
        source.write_text(json.dumps(self.fields), encoding="utf-8")
        result = subprocess.run(
            [sys.executable, SCRIPT, "--data", source, "--out", self.word, *args],
            env=dict(os.environ, PROJECT_OFFICE_STATE_DIR=str(self.directory / "state"), OFFICECLI_SKIP_UPDATE="1"),
            capture_output=True, text=True, timeout=40)
        self.assertEqual(result.returncode == 0, success, result.stderr + result.stdout)
        return result.stdout

    def test_number_date_and_no_overwrite(self):
        report = self.render()
        self.assertIn("2025-12-012", report)
        with ZipFile(self.word) as z:
            body = z.read("word/document.xml").decode()
            self.assertIn("2026.12.13", body)
            self.assertIn("2026年12月13日", body)
        original = self.draft.read_bytes()
        self.assertEqual(json.loads(original)["seq"], "012")
        self.fields["to"] = "第二家单位"
        self.render(success=False)
        self.assertEqual(original, self.draft.read_bytes())

    def test_missing_recipient_and_invalid_date(self):
        for field, invalid in [("to",""),("date","2025-02-29"),("numberMonth","13")]:
            with self.subTest(field=field):
                old = self.fields.get(field, "")
                self.fields[field] = invalid
                self.render(success=False)
                self.assertFalse(self.word.exists() or self.draft.exists())
                self.fields[field] = old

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
