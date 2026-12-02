# -*- coding: utf-8 -*-
"""原始材料压缩包解包、文件名指令解析与安全归档工具。

面向人工和 Agent 提供统一且默认只读的预处理辅助：
1. 自动修复 ZIP 中文编码（UTF-8 / CP437->GB18030）并安全解包；
2. 识别文件名中包含的自然语言指令（如“第9点补充，替换掉……”“删除/作废”等）；
3. 扫描纯白空白图片、EXIF 旋转图片、多页 PDF 内置空白页、同系列散页截图与目录参考 Excel；
4. 支持一键将散页截图（自动按 EXIF 转正并剔除纯白页）合成为单册 PDF，并将原始压缩包/被替换旧图安全归档。
"""

from __future__ import annotations

from dataclasses import asdict, dataclass
import io
import os
from pathlib import Path
import re
import shutil
from typing import Any, Dict, List, Optional, Sequence
import zipfile

from PIL import Image, ImageOps
import pymupdf

_RE_POINT_TARGET = re.compile(r"第\s*([0-9一二三四五六七八九十]+)\s*[点项条章节]")
_RE_REPLACE_KW = re.compile(r"(替换(?:掉)?|覆盖|代替|改用|更新为)")
_RE_SUPPLEMENT_KW = re.compile(r"(补充|补传|新增|增补)")
_RE_REMOVE_KW = re.compile(r"(删除|作废|去掉|剔除|不要)")
_IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}

_CN_MAP = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}


def _parse_section_number(token: str) -> Optional[int]:
    if token.isdigit():
        return int(token)
    if token in _CN_MAP:
        return _CN_MAP[token]
    if token.startswith("十") and len(token) == 2 and token[1] in _CN_MAP:
        return 10 + _CN_MAP[token[1]]
    return None


def decode_zip_member_name(info: zipfile.ZipInfo) -> str:
    """正确还原 ZIP 条目名称（兼容 Windows GBK/GB18030 未标记 UTF-8 压缩包）。"""
    name = info.filename
    if info.flag_bits & 0x800:
        return name
    try:
        raw = name.encode("cp437")
    except UnicodeEncodeError:
        return name
    for enc in ("utf-8", "gb18030", "gbk"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return name


def safe_extract_zip(zip_path: Path, dest_dir: Path) -> List[Path]:
    """安全解压 ZIP 到目标目录（处理中文编码并过滤 __MACOSX / 路径穿越）。"""
    src = Path(zip_path).resolve()
    dest = Path(dest_dir).resolve()
    dest.mkdir(parents=True, exist_ok=True)
    extracted: List[Path] = []
    with zipfile.ZipFile(src, "r") as zf:
        for info in zf.infolist():
            member_name = decode_zip_member_name(info).replace("\\", "/")
            parts = [p for p in member_name.split("/") if p and p != "."]
            if not parts or any(p == ".." for p in parts):
                continue
            if "__MACOSX" in parts or parts[-1].startswith("._") or parts[-1] == ".DS_Store":
                continue
            target = (dest / Path(*parts)).resolve()
            if not target.is_relative_to(dest):
                raise ValueError(f"ZIP 条目路径越界: {member_name}")
            if info.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info, "r") as fin, open(target, "wb") as fout:
                shutil.copyfileobj(fin, fout)
            extracted.append(target)
    return extracted


def parse_filename_instruction(filename: str) -> Optional[Dict[str, Any]]:
    """从文件名中提取人工指示（目标序号、动作类型与匹配关键词）。"""
    stem = Path(filename).stem
    action: Optional[str] = None
    if _RE_REPLACE_KW.search(stem):
        action = "replace"
    elif _RE_REMOVE_KW.search(stem):
        action = "remove"
    elif _RE_SUPPLEMENT_KW.search(stem):
        action = "supplement"

    section_match = _RE_POINT_TARGET.search(stem)
    section_no = _parse_section_number(section_match.group(1)) if section_match else None
    if action is None and section_no is None:
        return None

    cleaned = stem
    if section_match:
        cleaned = cleaned[section_match.end() :]
    cleaned = _RE_REPLACE_KW.sub(" ", cleaned)
    cleaned = _RE_REMOVE_KW.sub(" ", cleaned)
    cleaned = _RE_SUPPLEMENT_KW.sub(" ", cleaned)
    cleaned = re.sub(r"(?:印证材料|附件)", " ", cleaned)
    cleaned = re.sub(r"[，,。；;、()（）\[\]的了]", " ", cleaned)
    keywords = [tok.strip() for tok in cleaned.split() if len(tok.strip()) >= 2]
    return {
        "filename": Path(filename).name,
        "action": action or "supplement",
        "target_section": section_no,
        "keywords": keywords,
    }


def _match_candidate_targets(instruction: Dict[str, Any], target_dir: Path) -> List[str]:
    if not target_dir.is_dir():
        return []
    sec_no = instruction.get("target_section")
    keywords = instruction.get("keywords") or []
    prefix = f"{sec_no:02d}_" if isinstance(sec_no, int) else None
    candidates: List[tuple[int, str]] = []
    for item in sorted(target_dir.rglob("*")):
        if not item.is_file() or item.name.startswith((".", "~$")):
            continue
        rel = item.relative_to(target_dir).as_posix()
        score = 0
        if prefix and rel.startswith(prefix):
            score += 3
        for kw in keywords:
            if kw in item.name or kw in rel:
                score += 2
        if score > 0:
            candidates.append((score, rel))
    candidates.sort(key=lambda pair: (-pair[0], pair[1]))
    return [rel for _, rel in candidates[:5]]


def _is_blank_image_file(img_path: Path) -> bool:
    import numpy as np

    with Image.open(str(img_path)) as im:
        arr = np.asarray(im.convert("L"))
    if arr.size == 0:
        return True
    return bool(arr.min() >= 250 or int((arr < 245).sum()) < 15)


def merge_images_to_pdf(image_paths: Sequence[Path], pdf_out: Path, skip_blank: bool = True) -> Dict[str, Any]:
    """将按顺序排列的多张图片（自动 EXIF 转正并跳过纯白页）合成为单册 PDF。"""
    out = Path(pdf_out).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    kept: List[str] = []
    skipped_blank: List[str] = []
    doc = pymupdf.open()
    try:
        for img_path in image_paths:
            p = Path(img_path)
            if skip_blank and _is_blank_image_file(p):
                skipped_blank.append(p.name)
                continue
            with Image.open(str(p)) as im:
                try:
                    orient = int(im.getexif().get(274, 1) or 1)
                except Exception:
                    orient = 1
                img_fixed = ImageOps.exif_transpose(im) if orient != 1 else im
                rgb = img_fixed if img_fixed.mode == "RGB" else img_fixed.convert("RGB")
                buf = io.BytesIO()
                rgb.save(buf, format="PNG", optimize=False)
                img_bytes = buf.getvalue()
                w_px, h_px = rgb.size
            page = doc.new_page(width=float(w_px), height=float(h_px))
            page.insert_image(pymupdf.Rect(0, 0, float(w_px), float(h_px)), stream=img_bytes)
            kept.append(p.name)
        if len(doc) == 0:
            raise ValueError("待合并图片全部为空白页，无法生成有效 PDF。")
        doc.save(str(out))
    finally:
        doc.close()
    return {"pdf_out": str(out), "pages_kept": len(kept), "kept": kept, "skipped_blank": skipped_blank}


def inspect_staging_directory(raw_dir: Path, target_dir: Optional[Path] = None) -> Dict[str, Any]:
    """只读扫描原始素材目录，输出压缩包、文件名指令、EXIF 旋转、纯白图片与参考清单摘要。"""
    root = Path(raw_dir).resolve()
    tgt = Path(target_dir).resolve() if target_dir else root
    archives: List[Dict[str, Any]] = []
    instructions: List[Dict[str, Any]] = []
    exif_rotated: List[Dict[str, Any]] = []
    blank_images: List[str] = []
    spreadsheets: List[str] = []
    image_sequences: Dict[str, List[str]] = {}

    for item in sorted(root.rglob("*")):
        if not item.is_file() or item.name.startswith((".", "~$")):
            continue
        rel = item.relative_to(root).as_posix()
        ext = item.suffix.lower()
        if ext == ".zip":
            try:
                with zipfile.ZipFile(item, "r") as zf:
                    members = [
                        decode_zip_member_name(info)
                        for info in zf.infolist()
                        if not info.is_dir() and "__MACOSX" not in info.filename and not Path(info.filename).name.startswith("._")
                    ]
                archives.append({"archive": rel, "member_count": len(members), "sample_members": members[:8]})
            except zipfile.BadZipFile:
                archives.append({"archive": rel, "error": "损坏或非标准 ZIP"})
        elif ext in (".xlsx", ".xls", ".csv"):
            spreadsheets.append(rel)
        elif ext in _IMAGE_EXTS:
            parent_rel = item.parent.relative_to(root).as_posix()
            image_sequences.setdefault(parent_rel, []).append(item.name)
            try:
                with Image.open(str(item)) as im:
                    orient = int(im.getexif().get(274, 1) or 1)
                    if orient in (2, 3, 4, 5, 6, 7, 8):
                        exif_rotated.append({"file": rel, "exif_orientation": orient})
                if _is_blank_image_file(item):
                    blank_images.append(rel)
            except Exception:
                pass

        inst = parse_filename_instruction(item.name)
        if inst is not None:
            inst["path"] = rel
            inst["candidate_targets"] = _match_candidate_targets(inst, tgt)
            instructions.append(inst)

    multi_image_folders = [
        {"folder": folder, "count": len(names), "files": names}
        for folder, names in sorted(image_sequences.items())
        if len(names) >= 3
    ]
    return {
        "raw_dir": str(root),
        "target_dir": str(tgt),
        "archives": archives,
        "spreadsheets": spreadsheets,
        "instructions": instructions,
        "exif_rotated_images": exif_rotated,
        "blank_images": blank_images,
        "multi_image_folders": multi_image_folders,
    }


def apply_intake_plan(
    raw_dir: Path,
    target_dir: Path,
    archive_dir: Path,
    extract_zips: bool = True,
    apply_replacements: bool = False,
) -> Dict[str, Any]:
    """按安全流程执行解包与高置信替换，并将原包与被替换旧文件归档至 archive_dir。"""
    root = Path(raw_dir).resolve()
    tgt = Path(target_dir).resolve()
    arc = Path(archive_dir).resolve()
    arc.mkdir(parents=True, exist_ok=True)
    tgt.mkdir(parents=True, exist_ok=True)

    actions: List[Dict[str, Any]] = []
    if extract_zips:
        for zpath in sorted(root.rglob("*.zip")):
            sub_dest = tgt / zpath.stem
            extracted = safe_extract_zip(zpath, sub_dest)
            archived_zip = arc / zpath.name
            if zpath != archived_zip:
                shutil.move(str(zpath), str(archived_zip))
            actions.append({
                "op": "extract_and_archive_zip",
                "zip": zpath.name,
                "extracted_count": len(extracted),
                "dest": str(sub_dest),
                "archived_to": str(archived_zip),
            })

    if apply_replacements:
        scan = inspect_staging_directory(tgt, tgt)
        for inst in scan["instructions"]:
            if inst["action"] != "replace" or len(inst["candidate_targets"]) != 1:
                continue
            src_file = (tgt / inst["path"]).resolve()
            old_rel = inst["candidate_targets"][0]
            old_file = (tgt / old_rel).resolve()
            if not src_file.is_file() or not old_file.is_file() or src_file == old_file:
                continue
            backup_path = arc / "replaced" / old_rel
            backup_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(old_file), str(backup_path))
            new_dest = old_file.with_suffix(src_file.suffix.lower())
            shutil.move(str(src_file), str(new_dest))
            actions.append({
                "op": "replace_and_archive_old",
                "instruction_file": inst["path"],
                "replaced": old_rel,
                "new_file": new_dest.relative_to(tgt).as_posix(),
                "archived_old": str(backup_path),
            })

    return {"raw_dir": str(root), "target_dir": str(tgt), "archive_dir": str(arc), "actions": actions}


def format_intake_report(report: Dict[str, Any]) -> str:
    """将扫描结果格式化为易读整理清单，便于人工或 Agent 下一步执行。"""
    lines = [
        "=" * 65,
        f"原始素材整理分析报告: {report['raw_dir']}",
        "=" * 65,
        f"- 发现压缩包: {len(report['archives'])} 个",
        f"- 文件名操作指令: {len(report['instructions'])} 条",
        f"- 需转正 EXIF 图片: {len(report['exif_rotated_images'])} 张",
        f"- 疑似纯白空白图片: {len(report['blank_images'])} 张",
        f"- 连续多图目录（可合并 PDF）: {len(report['multi_image_folders'])} 个",
        f"- 参考表格清单: {len(report['spreadsheets'])} 个",
    ]
    for arc in report["archives"]:
        if "error" in arc:
            lines.append(f"  [压缩包] {arc['archive']}: {arc['error']}")
        else:
            lines.append(f"  [压缩包] {arc['archive']} (共 {arc['member_count']} 项)")
    for inst in report["instructions"]:
        cands = ", ".join(inst["candidate_targets"]) if inst["candidate_targets"] else "未自动匹配到单一候选，需人工/Agent 确认"
        lines.append(f"  [指令] {inst['filename']} -> action={inst['action']}, section={inst['target_section']}, keywords={inst['keywords']}")
        lines.append(f"         候选目标: {cands}")
    for b in report["blank_images"]:
        lines.append(f"  [空白图] {b}")
    for ex in report["exif_rotated_images"]:
        lines.append(f"  [EXIF旋转] {ex['file']} (orientation={ex['exif_orientation']}; 引擎直插时会自动转正)")
    for seq in report["multi_image_folders"]:
        lines.append(f"  [散图组] {seq['folder']} ({seq['count']} 张: {', '.join(seq['files'][:4])}...)")
    return "\n".join(lines)
