"""在项目之间复用 Word 原稿及内置文种。原稿和填报数据只在本机处理。"""
from pathlib import Path
import shutil
import subprocess
import sys

from letter import engine_path, script_path

USAGE = """用法
  templates.py word inspect 原稿.docx [--suggest] [--blocks]
  templates.py word make 原稿.docx [--map 位置.json] --out 空白.dotx
  templates.py word fill 空白.dotx --values 本次.json --out 填报.docx
  templates.py preset list [--details]
  templates.py preset describe 文种
  templates.py preset new 文种 新草稿.json
  templates.py preset make 草稿.json 我的.模板.json 模板名 [--organization] [--wording] [--no-rows]
  templates.py preset open 我的.模板.json 新草稿.json"""


def main(args):
    if not args or args[0] in ("-h", "--help"):
        print(USAGE)
        return 0
    if args[0] not in ("word", "preset"):
        raise ValueError(USAGE)
    word = args[0] == "word"
    tool = script_path(engine_path(), "word_template.py" if word else "preset.cjs")
    if not tool.is_file():
        raise ValueError("请先更新受信任的文书助手至 1.6.7 或更高版本。")
    # The fixed script and command come before all user-supplied arguments.
    runtime = [sys.executable, "-I", "-S"] if word else [shutil.which("node") or Path.home()/".local/bin/node"]
    return subprocess.run([*runtime, tool, *args[1:]], timeout=150).returncode


if __name__ == "__main__":
    try:
        sys.exit(main(sys.argv[1:]))
    except (OSError, ValueError, subprocess.SubprocessError) as exc:
        sys.exit(str(exc))
