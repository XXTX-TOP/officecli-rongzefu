"""Create a work contact letter and a reopenable draft with the desktop engine."""
import argparse
import base64
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

HERE = Path(__file__).resolve().parent
LIMIT = 120 * 1024 * 1024


def engine_path():
    # Never search the input directory or take executable paths from a draft.
    bundled = HERE.parent / "engine"
    default = Path.home() / "Documents" / "letter-assistant"
    root = bundled if bundled.is_dir() else Path(os.getenv("PROJECT_OFFICE_LETTER_HOME", default)).expanduser()
    engine = root / "src/engine.cjs"
    if not engine.is_absolute() or not engine.is_file():
        raise ValueError("找不到工作联系函助手引擎，请将 PROJECT_OFFICE_LETTER_HOME 指向受信任的 1.1.0 以上源码绝对目录。")
    return engine


def add_photos(data, photos):
    if not photos:
        return
    try:
        from PIL import Image
    except ImportError as exc:
        raise ValueError("从文件添加现场图片需要 Pillow。") from exc
    groups = data.get("blocks", [])
    size = 0
    for group, name in photos:
        index = int(group) - 1
        if not isinstance(groups, list) or not 0 <= index < len(groups) or not isinstance(groups[index], dict):
            raise ValueError("请按从 1 开始的材料组号指定图片。")
        pics = groups[index].setdefault("pics", [])
        if not isinstance(pics, list) or len(pics) >= 2:
            raise ValueError("每组最多两张照片。")
        path = Path(name)
        length = path.stat().st_size
        size += length
        if not path.is_file() or length > 20 * 1024**2 or size > 75 * 1024**2:
            raise ValueError("单张须在 20 MB 内，合计须在 75 MB 内。")
        with Image.open(path, formats=["PNG", "JPEG"]) as im:
            w, h = im.size
            if im.getexif().get(274) in (5, 6, 7, 8):
                w, h = h, w
            fmt = im.format.lower()
            im.load()
        url = f"data:image/{fmt};base64," + base64.b64encode(path.read_bytes()).decode("ascii")
        pics.append({"url": url, "w": w, "h": h})


def verify(doc, draft, report):
    data = json.loads(draft.read_text(encoding="utf-8"))
    with ZipFile(doc) as z:
        if z.testzip():
            raise ValueError("Word 压缩包损坏。")
        for part in z.namelist():
            if part.endswith((".xml", ".rels")):
                ET.fromstring(z.read(part))
        root = ET.fromstring(z.read("word/document.xml"))
        footer = z.read("word/footer1.xml")
        if report["number"] not in "".join(root.itertext()) or not all(
            field in footer for field in (b" PAGE ", b" NUMPAGES ")
        ):
            raise ValueError("未找到预期编号或页码域。")
        if data["embed"] and sum(name.endswith(".odttf") for name in z.namelist()) != 2:
            raise ValueError("内嵌字库不完整。")
        expected = 1 + sum(len(block["pics"]) for block in data["blocks"])
        if sum(name.startswith("word/media/") for name in z.namelist()) != expected:
            raise ValueError("照片数量不一致。")


def publish(pairs):
    created = []
    try:
        for source, target in pairs:
            with source.open("rb") as src, target.open("xb") as dst:
                created.append(target)
                shutil.copyfileobj(src, dst)
    except OSError:
        for path in created:
            path.unlink(missing_ok=True)
        raise


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--data", required=True, type=Path, help="内容 JSON 或桌面草稿")
    parser.add_argument("--out", required=True, type=Path, help="新文件.docx")
    parser.add_argument("--photo", nargs=2, action="append", metavar=("组号", "本机照片"))
    parser.add_argument("--case", help="复核记录的稳定标识")
    args = parser.parse_args()
    doc = args.out.absolute()
    draft = doc.with_suffix(".草稿.json")
    if doc.suffix.lower() != ".docx" or doc.exists() or draft.exists():
        raise ValueError("请使用新的 .docx 文件名，避免覆盖已有 Word 或草稿。")
    if not args.data.is_file() or args.data.stat().st_size > LIMIT:
        raise ValueError("请提供不超过 120 MB 的 JSON 文件。")
    data = json.loads(args.data.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError("请用 JSON 对象填写函件。")
    add_photos(data, args.photo)
    payload = json.dumps(data, ensure_ascii=False).encode()
    if len(payload) > LIMIT:
        raise ValueError("草稿超过 120 MB。")
    engine = engine_path()
    node = shutil.which("node") or Path.home() / ".local/bin/node"
    doc.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as folder:
        result = subprocess.run([node, engine, folder], input=payload, capture_output=True, timeout=120)
        if result.returncode:
            raise ValueError(result.stderr.decode(errors="replace").strip()[:400])
        report = json.loads(result.stdout)
        word, saved = Path(folder) / "letter.docx", Path(folder) / "draft.json"
        verify(word, saved, report)
        publish([(word, doc), (saved, draft)])
    verify(doc, draft, report)
    print(json.dumps(dict(report, word=str(doc), draft=str(draft)), ensure_ascii=False), flush=True)
    check = [sys.executable, HERE / "review.py", "check", doc]
    if args.case:
        check += ["--case", args.case]
    return subprocess.run(check, timeout=200).returncode


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (ValueError, OSError, subprocess.SubprocessError, BadZipFile, ET.ParseError) as exc:
        sys.exit(str(exc))
