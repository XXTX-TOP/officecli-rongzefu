"""Locate one trusted local letter installation for rendering, verification and templates."""
from __future__ import annotations

from dataclasses import dataclass
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys

SKILL = Path(__file__).resolve().parents[1]
LETTER_SKILL = Path("skills/work-contact-letter")


def node_path():
    # Never use a relative PATH entry or the Windows current-directory search.
    for folder in [*os.get_exec_path(), Path.home() / ".local/bin"]:
        if not Path(folder).is_absolute():
            continue
        node = shutil.which("node", path=str(folder))
        if node and Path(node).is_absolute() and Path(node).parent == Path(folder):
            return node
    raise ValueError("请在本机配置 Node.js 的绝对 PATH 目录。")


def local_file(root, relative):
    path = root / relative
    if not path.resolve().is_relative_to(root):
        raise ValueError("文书引擎或配套脚本指向安装目录以外，请核对安装来源。")
    return path


def read_version(root):
    # Sparse checkouts and standalone skills may not contain the plugin manifest.
    if root is None:
        return None
    file = local_file(root, ".codex-plugin/plugin.json")
    if not file.exists():
        return None
    if not file.is_file() or file.stat().st_size > 128 * 1024:
        raise ValueError("请核对文书助手版本清单。")
    info = json.loads(file.read_text(encoding="utf-8-sig"))
    if (not isinstance(info, dict) or info.get("name") != "work-contact-letter"
            or not isinstance(info.get("version"), str)
            or not re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+", info["version"])):
        raise ValueError("请核对文书助手名称和版本清单。")
    return info["version"]


@dataclass(frozen=True)
class Engine:
    origin: str
    root: Path
    version: str | None
    portable: bool

    def require(self, minimum):
        if self.version and tuple(map(int, self.version.split("."))) < minimum:
            raise ValueError("请更新文书助手至 " + ".".join(map(str, minimum)) + " 或更高版本。")

    @property
    def entry(self):
        return local_file(self.root, "engine/src/engine.cjs" if self.portable else "src/engine.cjs")

    def script(self, name):
        folder = Path("scripts") if self.portable else LETTER_SKILL / "scripts"
        return local_file(self.root, folder / name)

    def template_command(self, mode):
        word = mode == "word"
        self.require((1, 6, 7) if word else (1, 6, 8))
        tool = self.script("word_template.py" if word else "preset.cjs")
        if not tool.is_file():
            raise ValueError("请更新文书助手，原稿工具需 1.6.7 起，内置模板需 1.6.8 起。")
        # These two tools prefer an adjacent portable engine if present. Don't
        # let that silently replace a source installation selected for rendering.
        asset = "word-fields.json" if word else "template-preset.js"
        bundled = local_file(self.root, (tool.parents[1] / "engine/src" / asset).relative_to(self.root))
        if not self.portable and bundled.exists():
            raise ValueError("源码和离线模板引擎混装，请指定单一的文书助手安装目录。")
        if self.portable and not bundled.is_file():
            raise ValueError("离线模板工具不完整，请补全同一安装包的模板资源。")
        if word:
            return [sys.executable, "-I", "-S", "-X", "utf8", tool]
        # Even an unversioned older tool must reject this prefix before writing.
        return [node_path(), tool, "--require-library"]

    def info(self):
        # Exercise the actual guarded, read-only list command without any draft,
        # template library or project path. A version alone does not prove support.
        library = False
        try:
            result = subprocess.run([*self.template_command("preset"), "list"], timeout=15,
                                    stdin=subprocess.DEVNULL, capture_output=True)
            kinds = json.loads(result.stdout) if not result.returncode else None
            library = isinstance(kinds, list) and "工作联系函" in kinds
        except (OSError, ValueError, subprocess.SubprocessError):
            pass
        return {"origin": self.origin, "layout": "portable" if self.portable else "source",
                "version": self.version, "verifierFile": self.script("verify.py").is_file(),
                "wordTemplateFile": self.script("word_template.py").is_file(),
                "presetLibrary": library}


def locate():
    documents = Path.home() / "Documents/letter-assistant"
    if "PROJECT_OFFICE_LETTER_HOME" in os.environ:
        root = Path(os.environ["PROJECT_OFFICE_LETTER_HOME"]).expanduser()
        if not root.is_absolute():
            raise ValueError("PROJECT_OFFICE_LETTER_HOME 必须是受信任的绝对目录。")
        origin = "configured"
    elif (SKILL / "engine").is_dir():
        root, origin = SKILL / "engine", "bundled"
    elif (documents / "src/engine.cjs").is_file():
        root, origin = documents, "documents"
    else:
        root, origin = Path.home() / ".agents/skills/work-contact-letter", "portable"
    root = root.resolve()
    # An arbitrary source checkout named “engine” does not authorize scripts
    # from its parent. Only the known standalone skill layout has siblings.
    standalone = (root.name == "engine" and (root.parent.name == "work-contact-letter" or root.parent == SKILL)
                  and not (root / LETTER_SKILL / "scripts").is_dir())
    if standalone:
        root = root.parent
    portable = standalone or not (root / "src/engine.cjs").is_file()
    manifest = root
    if portable:
        if standalone or (root / "engine/src/engine.cjs").is_file():
            manifest = None
        else:
            root = local_file(root, LETTER_SKILL)
    engine = Engine(origin, root, read_version(manifest), portable)
    if not engine.entry.is_file():
        raise ValueError("找不到工作联系函助手引擎，请将 PROJECT_OFFICE_LETTER_HOME 指向受信任的源码或完整离线包绝对目录。")
    engine.require((1, 1, 0))
    return engine
