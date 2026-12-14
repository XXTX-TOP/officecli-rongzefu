"""在项目之间复用 Word 原稿及内置文种。原稿和填报数据只在本机处理。"""
import json
import os
from pathlib import Path
import shutil
import stat
import subprocess
import sys
import unicodedata

from letter import engine_path, script_path

USAGE = """用法
  templates.py word inspect 原稿.docx [--suggest] [--blocks]
  templates.py word make 原稿.docx [--map 位置.json] --out 空白.dotx
  templates.py word fill 空白.dotx --values 本次.json --out 填报.docx
  templates.py preset list [--details]
  templates.py preset describe 文种
  templates.py preset inspect 文件.模板.json
  templates.py preset new 文种 新草稿.json
  templates.py preset make 草稿.json 我的.模板.json 模板名 [--organization] [--wording] [--no-rows]
  templates.py preset open 我的.模板.json 新草稿.json
  templates.py library list [关键词]
  templates.py library inspect 模板名称
  templates.py library open 内置模板名称 新草稿.json
  templates.py library fill 原稿模板名称 --values 本次.json --out 填报.docx

名称可用相对路径。默认目录为 ~/Documents/项目文书助手/通用模板，
可用 PROJECT_OFFICE_TEMPLATE_HOME 指定其他绝对目录。"""


def command(mode):
    word = mode == "word"
    tool = script_path(engine_path(), "word_template.py" if word else "preset.cjs")
    if not tool.is_file():
        raise ValueError("请先更新受信任的文书助手，原稿工具需 1.6.7 起，内置模板需 1.6.8 起。")
    # The fixed script and command come before all user-supplied arguments.
    if word:
        return [sys.executable, "-I", "-S", "-X", "utf8", tool]
    # A pre-library engine refuses this first argument before it can open or
    # save any draft. No separate version probe or second Node process.
    return [shutil.which("node") or Path.home() / ".local/bin/node", tool, "--require-library"]


def execute(mode, *args, capture=False):
    result = subprocess.run([*command(mode), *args], timeout=150,
                            stdout=subprocess.PIPE if capture else None,
                            stderr=subprocess.PIPE if mode == "preset" else None)
    if mode == "preset" and result.returncode == 1:
        raise ValueError("当前引擎不支持通用模板检查，请更新文书助手至 1.6.8 或更高版本。Word 原稿仍可单独使用。")
    if result.stderr:
        sys.stderr.write(result.stderr.decode("utf-8", errors="replace"))
    result.check_returncode()
    return result.stdout


def key(text):
    return unicodedata.normalize("NFC", text).casefold()


def excluded(entry):
    if entry.name.startswith((".", "~$")) or entry.is_symlink():
        return True
    if os.name == "nt":
        info = entry.stat(follow_symlinks=False)
        return bool(info.st_file_attributes & stat.FILE_ATTRIBUTE_HIDDEN
                    or getattr(info, "st_reparse_tag", None) == stat.IO_REPARSE_TAG_MOUNT_POINT)
    if sys.platform == "darwin":
        return bool(entry.stat(follow_symlinks=False).st_flags & stat.UF_HIDDEN)
    return False


def catalog():
    """Read names only. A failed scan must never look like a unique match."""
    root = Path(os.environ.get("PROJECT_OFFICE_TEMPLATE_HOME", Path.home() / "Documents/项目文书助手/通用模板"))
    if not root.is_absolute():
        raise ValueError("PROJECT_OFFICE_TEMPLATE_HOME 必须是绝对目录。")
    if root.is_symlink() or getattr(root, "is_junction", lambda: False)():
        raise ValueError("请使用模板库的实际目录，不要使用链接目录。")
    try:
        root = root.resolve(strict=True)
    except FileNotFoundError:
        return root, []
    folders, rows = [root], []
    while folders:
        folder = folders.pop()
        if folder.resolve(strict=True) != folder:
            raise ValueError("模板目录已变化，请重新查询。")
        with os.scandir(folder) as entries:
            for entry in entries:
                name = entry.name
                if excluded(entry):
                    continue
                if entry.is_dir(follow_symlinks=False):
                    folders.append(Path(entry.path))
                    continue
                if not entry.is_file(follow_symlinks=False):
                    continue
                for suffix, mode in ((".dotx", "word"), (".模板.json", "preset")):
                    if name.lower().endswith(suffix):
                        relative = Path(entry.path).relative_to(root).as_posix()
                        rows.append({"path": relative, "name": name[:-len(suffix)], "type": mode})
                        break
    return root, sorted(rows, key=lambda row: key(row["path"]))


def choose(rows, query):
    # Only select catalog entries. Never append a user-supplied path to the root.
    query = key(query.strip().replace("\\", "/"))
    qualified = "/" in query
    query = query.removeprefix("./")
    if ":" in query or any(not p or p.startswith((".", "~$")) for p in query.split("/")):
        raise ValueError("请提供模板名称或库内相对路径。")
    folder, _, name = query.rpartition("/")
    if qualified:
        rows = [r for r in rows if key(r["path"].rpartition("/")[0]) == folder]
    for matches in (
        lambda row: key(Path(row["path"]).name) == name,
        lambda row: key(row["name"]) == name,
        lambda row: name in key(row["name"]),
    ):
        found = [row for row in rows if matches(row)]
        if len(found) > 1:
            raise ValueError("匹配到多份模板，请用 library list 查看并指定相对路径。根目录文件可加 ./ 前缀。")
        if found:
            return found[0]
    raise ValueError("未找到模板，请用 library list 检查名称和目录。")


def library(args):
    if not args or args[0] not in ("list", "inspect", "open", "fill"):
        raise ValueError(USAGE)
    action, *rest = args
    root, rows = catalog()
    if action == "list" and len(rest) <= 1:
        term = key(rest[0].strip().replace("\\", "/")) if rest else ""
        print(json.dumps([r for r in rows if term in key(r["path"])], ensure_ascii=False))
        return 0
    if not rest or action == "list":
        raise ValueError(USAGE)
    row = choose(rows, rest[0])
    source = root / row["path"]
    if source.resolve(strict=True) != source or not source.is_file():
        raise ValueError("模板路径已变化，请重新查询。")
    if action == "inspect" and len(rest) == 1:
        data = json.loads(execute(row["type"], "inspect", source, capture=True))
        info = {"details": data} if row["type"] == "word" else {"details": data["details"], "options": data["options"]}
        print(json.dumps({**row, **info}, ensure_ascii=False))
        return 0
    if action == "open" and len(rest) == 2:
        if row["type"] != "preset":
            raise ValueError("请用 library fill 填写 Word 原稿模板。")
    elif action == "fill" and len(rest) == 5 and set(rest[1::2]) == {"--values", "--out"}:
        if row["type"] != "word":
            raise ValueError("请用 library open 从内置模板新建草稿。")
    else:
        raise ValueError(USAGE)
    execute(row["type"], action, source, *rest[1:])
    return 0


def main(args):
    if not args or args[0] in ("-h", "--help"):
        print(USAGE)
        return 0
    if args[0] == "library":
        return library(args[1:])
    if args[0] not in ("word", "preset"):
        raise ValueError(USAGE)
    execute(*args)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main(sys.argv[1:]))
    except subprocess.CalledProcessError as exc:
        # The engine already reported the reason. Avoid printing local paths twice.
        sys.exit(exc.returncode)
    except (OSError, ValueError, subprocess.SubprocessError) as exc:
        sys.exit(str(exc))
