"""使用工作联系函助手生成工作联系函或项目文书，另存 Word 和可重开的草稿。"""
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

from letter_engine import locate, node_path

HERE = Path(__file__).resolve().parent
LIMIT = 120 * 1024 * 1024


def add_photos(data, photos, *, sheet=False):
    if not photos:
        return
    try:
        from PIL import Image
    except ImportError as exc:
        raise ValueError("从文件添加现场图片需要 Pillow。") from exc
    groups = data.get("blocks", [])
    if sheet and (data.get("kind") not in {"突发事件处理记录表", "维改工程需求申请表", "装修施工温馨提示"}
                  or not isinstance(data.get("sheet"), dict)):
        raise ValueError("表单照片仅用于突发事件处理记录表、维改工程需求申请表和装修施工温馨提示。")
    size = 0
    for group, name in photos:
        if sheet:
            pics = data["sheet"].setdefault("photos", [])
            if not isinstance(pics, list) or len(pics) >= 12:
                raise ValueError("每张表单最多十二张照片。")
        else:
            index = int(group) - 1
            if not isinstance(groups, list) or not 0 <= index < len(groups) or not isinstance(groups[index], dict):
                raise ValueError("请按从 1 开始的材料组号指定图片。")
            pics = groups[index].setdefault("pics", [])
            if not isinstance(pics, list) or len(pics) >= 2:
                raise ValueError("每组最多两张照片。")
        path = Path(name)
        length = path.stat().st_size
        size += length
        limit = 70 if sheet else 75
        if not path.is_file() or length > 20 * 1024**2 or size > limit * 1024**2:
            raise ValueError(f"单张须在 20 MB 内，合计须在 {limit} MB 内。")
        with Image.open(path, formats=["PNG", "JPEG"]) as im:
            w, h = im.size
            if sheet and (w*h > 45000000 or max(w, h) > 30000):
                raise ValueError("表单照片超过尺寸上限。")
            if im.getexif().get(274) in (5, 6, 7, 8):
                w, h = h, w
            fmt = im.format.lower()
            im.load()
        url = f"data:image/{fmt};base64," + base64.b64encode(path.read_bytes()).decode("ascii")
        pics.append({"url": url, "w": w, "h": h})


def verify_legacy_letter(doc, data, report):
    # Retain the minimal plain-letter check for old standalone source copies.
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
        fonts = sum(name.endswith(".odttf") for name in z.namelist())
        if data.get("typography") or data.get("marks"):
            raise ValueError("带样式的函件需要配套复核脚本。")
        elif fonts != 2 * int(data["embed"]):
            raise ValueError("内嵌字库不完整。")
        expected = 1 + sum(len(block["pics"]) for block in data["blocks"])
        if sum(name.startswith("word/media/") and not name.endswith(".svg") for name in z.namelist()) != expected:
            raise ValueError("照片数量不一致。")


def verify_render(verifier, folder, expected):
    check = subprocess.run(
        [sys.executable, "-I", "-S", "-X", "utf8", verifier, folder], capture_output=True,
        text=True, encoding="utf-8", timeout=120,
    )
    if check.returncode or check.stdout.strip() != expected:
        reason = check.stderr.strip().splitlines()
        raise ValueError("项目文书复核未通过。" + (reason[-1][:220] if reason else "请核对文种。"))


def check_pair(pairs):
    # Read both final files without filecmp's metadata cache. The draft can be
    # modified independently while OfficeCLI is looking at the Word copy.
    for source, target in pairs:
        if target.is_symlink() or not target.is_file():
            raise OSError("成稿或草稿文件已变化，请重新复核。")
        with source.open("rb") as src, target.open("rb") as dst:
            while True:
                block = src.read(1024 * 1024)
                if block != dst.read(1024 * 1024):
                    raise OSError("成稿或草稿与已复核的文件不一致，请重新复核。")
                if not block:
                    break


def publish(pairs):
    created = []
    try:
        for source, target in pairs:
            with source.open("rb") as src, open(target, "xb", opener=private_file) as dst:
                created.append((target, os.fstat(dst.fileno())))
                shutil.copyfileobj(src, dst)
        check_pair(pairs)
    except OSError:
        for path, original in created:
            if path.exists() and os.path.samestat(path.lstat(), original):
                path.unlink(missing_ok=True)
        raise


def private_file(path, flags):
    return os.open(path, flags, 0o600)


def check_input(data, engine):
    if not isinstance(data, dict):
        raise ValueError("请用 JSON 对象填写文书。")
    if data.get("format") == "project-template/v1":
        raise ValueError("请先用 templates.py preset open 从模板新建草稿，补充本次资料后再出稿。")
    if data.get("format", "letter-assistant/v1") not in ("project-document/v1", "letter-assistant/v1"):
        raise ValueError("无法识别草稿格式，请使用工作联系函或项目文书草稿。")
    project = data.get("format") == "project-document/v1"
    if project:
        if not isinstance(data.get("kind"), str) or not data["kind"].strip():
            raise ValueError("请明确项目文书的文种 kind。")
        # The first project-document engine already supported minutes and
        # rectification reports. Only require newer versions for later kinds.
        minimum = {"项目请示": (1, 4, 0), "户内整改日报": (1, 5, 0)}
        engine.require(minimum.get(data["kind"], (1, 3, 0)))
    verifier = engine.script("verify.py")
    if verifier.is_file():
        return project, verifier
    if (project or engine.version or data.get("marks") or data.get("typography")
            or (engine.entry.parent / "paired-output.cjs").is_file()):
        raise ValueError("未找到同一安装目录的配套复核脚本，请补全工作联系函助手。")
    return False, None


def check_draft(saved, data, project):
    if saved.stat().st_size > LIMIT:
        raise ValueError("生成的草稿超过可重开的 120 MB 上限。")
    draft = json.loads(saved.read_text(encoding="utf-8"))
    if not isinstance(draft, dict):
        raise ValueError("生成的草稿不可重开。")
    if project:
        if draft.get("format") != data["format"] or draft.get("kind") != data["kind"]:
            raise ValueError("生成的草稿文种不符。")
        if isinstance(data.get("sheet"), dict):
            sheet = draft.get("sheet")
            if not isinstance(sheet, dict) or sheet.get("photos", []) != data["sheet"].get("photos", []):
                raise ValueError("表单草稿的照片或顺序与本次输入不符。")
    else:
        if (type(draft.get("version")) is not int or draft["version"] != 1
                or any(draft.get(k) != data.get(k) for k in ("subject", "to", "body"))):
            raise ValueError("草稿版本、主题、主送或正文与本次输入不符。")
        blocks = draft.get("blocks")
        if (not isinstance(blocks, list) or len(blocks) != len(data.get("blocks", []))
                or any(not isinstance(b, dict) or b.get("pics") != original.get("pics", [])
                       for b, original in zip(blocks, data.get("blocks", [])))):
            raise ValueError("联系函草稿的材料组或照片与本次输入不符。")
    return draft


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--engine-info", action="store_true", help="只查本机引擎版本和模板能力")
    parser.add_argument("--data", type=Path, help="内容 JSON 或桌面草稿")
    parser.add_argument("--out", type=Path, help="新文件.docx")
    parser.add_argument("--photo", nargs=2, action="append", metavar=("组号", "本机照片"))
    parser.add_argument("--sheet-photo", type=Path, action="append", help="指定表单用的本地现场照片，可重复")
    parser.add_argument("--case", help="复核记录的稳定标识")
    args = parser.parse_args()
    if args.engine_info:
        if any((args.data, args.out, args.photo, args.sheet_photo, args.case)):
            parser.error("--engine-info 须单独使用。")
        print(json.dumps(locate().info(), ensure_ascii=False))
        return 0
    if not args.data or not args.out:
        parser.error("出稿需要 --data 和 --out。")
    doc = args.out.absolute()
    draft = doc.with_suffix(".草稿.json")
    if doc.suffix.lower() != ".docx" or any(p.exists() or p.is_symlink() for p in (doc, draft)):
        raise ValueError("请使用新的 .docx 文件名，避免覆盖已有 Word 或草稿。")
    if not args.data.is_file() or args.data.stat().st_size > LIMIT:
        raise ValueError("请提供不超过 120 MB 的 JSON 文件。")
    data = json.loads(args.data.read_text(encoding="utf-8-sig"))
    engine = locate()
    project, verifier = check_input(data, engine)
    if project:
        if args.photo:
            raise ValueError("--photo 只适用于工作联系函的材料组。")
        if args.sheet_photo:
            add_photos(data, [(None, path) for path in args.sheet_photo], sheet=True)
        if data.get("kind") == "项目请示" and data.get("date") == "" and data.get("showDate", True):
            # An undated request template follows the engine's local calendar.
            del data["date"]
    else:
        if args.sheet_photo:
            raise ValueError("工作联系函请使用 --photo 和材料组号。")
        add_photos(data, args.photo)
    payload = json.dumps(data, ensure_ascii=False).encode()
    if len(payload) > LIMIT:
        raise ValueError("草稿超过 120 MB。")
    doc.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as folder:
        result = subprocess.run([node_path(), engine.entry, folder], input=payload, capture_output=True, timeout=120)
        del payload
        if result.returncode:
            raise ValueError(result.stderr.decode(errors="replace").strip()[:400])
        report = json.loads(result.stdout)
        word, saved = Path(folder) / "letter.docx", Path(folder) / "draft.json"
        if not isinstance(report, dict) or (not project and not isinstance(report.get("number"), str)):
            raise ValueError("文书引擎未返回有效的生成结果。")
        if any(p.is_symlink() or not p.is_file() for p in (word, saved)):
            raise ValueError("文书引擎未生成完整的 Word 和草稿。")
        if verifier is not None:
            verify_render(verifier, folder, data["kind"] if project else report["number"])
        checked = check_draft(saved, data, project)
        if verifier is None:
            try:
                verify_legacy_letter(word, checked, report)
            except (KeyError, TypeError) as exc:
                raise ValueError("旧版函件或草稿缺少复核所需内容。") from exc
        if project:
            report["kind"] = data["kind"]
            if data["kind"] == "户内整改日报":
                # Carry all five rates and six balances from the verified draft.
                daily = checked.get("daily")
                if not isinstance(daily, dict):
                    raise ValueError("草稿缺少日报数据。")
                for key in ("rate", "open", "partial", "urgentOpen", "urgentPartial", "soldOpen",
                            "unsoldOpen", "urgentRate", "urgentHomeRate", "soldRate", "unsoldRate"):
                    if key in daily:
                        report[key] = daily[key]
        del checked
        pairs = [(word, doc), (saved, draft)]
        publish(pairs)
        check = [sys.executable, "-X", "utf8", HERE / "review.py", "check", doc]
        if args.case:
            check += ["--case", args.case]
        review = subprocess.run(check, stdout=subprocess.PIPE, encoding="utf-8", timeout=200)
        check_pair(pairs)
        print(json.dumps(dict(report, word=str(doc), draft=str(draft), engineVersion=engine.version,
                              verificationMode="engine" if verifier else "legacy",
                              pairVerified=True, reviewPassed=review.returncode == 0), ensure_ascii=False))
        print(review.stdout, end="")
        return review.returncode


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (ValueError, OSError, subprocess.SubprocessError, BadZipFile, ET.ParseError) as exc:
        sys.exit(str(exc))
