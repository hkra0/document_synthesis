# -*- coding: utf-8 -*-
"""
多源材料渲染调度模块
包含 Word 节点克隆与样式展平、PDF 渲染排版、图片居中与大纲树递归渲染调度
"""
import io
import re
import copy
from pathlib import Path
from typing import Dict, Any, List, Optional
from PIL import Image, ImageOps
import pymupdf
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_SECTION_START, WD_ORIENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

from .styles import (
    DEFAULT_FONTS,
    PPR_ORDER,
    SECTPR_ORDER,
    apply_standard_page_setup,
    setup_footer,
    merge_styles_into_doc,
    remap_element_style_ids,
    inline_style_properties,
    normalize_openxml_element_order,
    add_heading_paragraph,
    set_run_fonts
)
from .layout import (
    RenderContext,
    apply_section_spec,
    adapt_table_to_content_box,
    apply_table_pagination_guards,
)
from .sanitizers import PdfPageSanitizer
from .scanner import CN_NUMS

# 记录上一个节点是否以横版分节结尾
LAST_RENDERED_LANDSCAPE = [False]


def _context_is_preserve(context: Optional[RenderContext]) -> bool:
    policy = getattr(context, "formatting_policy", None) if context is not None else None
    return bool(policy and policy.mode == "preserve")


def _context_preserves_geometry(context: Optional[RenderContext]) -> bool:
    policy = getattr(context, "formatting_policy", None) if context is not None else None
    return bool(policy and (policy.mode == "preserve" or (policy.mode == "mixed" and policy.page_policy == "source")))


def _copy_section_stories(source_section, target_section) -> None:
    """复制简单页眉页脚内容，保持 preserve/source 下的故事流不被默认模板替换。"""
    for attr in ("header", "footer", "first_page_header", "first_page_footer", "even_page_header", "even_page_footer"):
        try:
            source_story = getattr(source_section, attr)
            target_story = getattr(target_section, attr)
            target_story.is_linked_to_previous = False
            for child in list(target_story._element):
                target_story._element.remove(child)
            for child in source_story._element:
                target_story._element.append(copy.deepcopy(child))
        except Exception:
            continue


def _clone_opc_part_into_doc(source_part, src_doc: Document, dst_doc: Document):
    """递归克隆非图片 OPC 部件（如图表 chart.xml、内嵌 Excel、SmartArt 部件）及其子关系。"""
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part

    part_cache = getattr(dst_doc, "_synth_copied_opc_parts", None)
    if part_cache is None:
        part_cache = {}
        setattr(dst_doc, "_synth_copied_opc_parts", part_cache)

    cache_key = (id(src_doc.part), str(source_part.partname))
    if cache_key in part_cache:
        return part_cache[cache_key]

    used_partnames = {str(p.partname) for p in dst_doc.part.package.iter_parts()}
    src_path = Path(str(source_part.partname))
    suffix = src_path.suffix
    parent_dir = str(src_path.parent).rstrip("/")
    if parent_dir in ("/word/charts", "/word/embeddings", "/word/diagrams"):
        base_dir = parent_dir
        prefix = "synthChart" if parent_dir.endswith("charts") else (
            "synthEmbed" if parent_dir.endswith("embeddings") else "synthDiagram"
        )
    else:
        base_dir = "/word"
        prefix = "synthPart"

    index = len(used_partnames) + 1
    new_name = f"{base_dir}/{prefix}{index}{suffix}"
    while new_name in used_partnames:
        index += 1
        new_name = f"{base_dir}/{prefix}{index}{suffix}"

    try:
        cloned_part = type(source_part).load(
            PackURI(new_name),
            source_part.content_type,
            source_part.blob,
            dst_doc.part.package,
        )
    except Exception:
        cloned_part = Part(
            PackURI(new_name),
            source_part.content_type,
            source_part.blob,
            dst_doc.part.package,
        )
    # 尽早写入缓存，防止部件间循环引用死循环
    part_cache[cache_key] = cloned_part

    for rel in source_part.rels.values():
        target = rel.target_ref if rel.is_external else _clone_opc_part_into_doc(rel.target_part, src_doc, dst_doc)
        cloned_part.rels.add_relationship(
            rel.reltype,
            target,
            rel.rId,
            rel.is_external,
        )
    return cloned_part


def _prune_broken_chart_containers(cloned) -> None:
    """移除源文档本身已缺失 r:id 的损坏图表容器，避免产出 Word 拒绝打开的空 <c:chart/>。"""
    c_chart_tag = "{http://schemas.openxmlformats.org/drawingml/2006/chart}chart"
    r_id_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    mc_alt_tag = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
    w_drawing_tag = qn("w:drawing")
    for chart in list(cloned.iter(c_chart_tag)):
        if chart.get(r_id_attr):
            continue
        target = chart
        anc = chart.getparent()
        while anc is not None and anc is not cloned:
            if anc.tag in (w_drawing_tag, mc_alt_tag):
                target = anc
                if anc.tag == mc_alt_tag:
                    break
            anc = anc.getparent()
        parent = target.getparent()
        if parent is not None:
            parent.remove(target)


def copy_element_with_rels(elem, src_doc: Document, dst_doc: Document):
    """深拷贝 XML 节点，处理 OLE/绝对定位图形，并完整重映射图片、图表、超链接与内嵌部件关系。"""
    cloned = copy.deepcopy(elem)
    ns = {
        'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
        'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        'o': 'urn:schemas-microsoft-com:office:office',
        'v': 'urn:schemas-microsoft-com:vml'
    }
    
    # 将包含 v:imagedata 的 w:object 转为静态 w:pict，避免保留 Excel 动态链接。
    for obj in list(cloned.findall(f'.//{{{ns["w"]}}}object')):
        shapes = obj.findall(f'.//{{{ns["v"]}}}shape')
        if shapes:
            pict = OxmlElement('w:pict')
            for sh in shapes:
                sh.attrib.pop(f'{{{ns["o"]}}}ole', None)
                sh.attrib.pop('ole', None)
                style = sh.get('style', '')
                if 'position:absolute' in style:
                    cleaned_style = ';'.join([s for s in style.split(';') if not any(s.strip().startswith(k) for k in ['position', 'margin-left', 'margin-top', 'z-index', 'left', 'top'])])
                    sh.set('style', cleaned_style)
                pict.append(sh)
            parent = obj.getparent()
            if parent is not None:
                parent.replace(obj, pict)
        else:
            parent = obj.getparent()
            if parent is not None:
                parent.remove(obj)

    # 移除残留的 OLEObject
    for ole in list(cloned.findall(f'.//{{{ns["o"]}}}OLEObject')):
        parent = ole.getparent()
        if parent is not None:
            parent.remove(ole)

    # 将 v:textbox 内的图片转为普通内联图片，避免绝对定位对象相互遮挡。
    for tb in list(cloned.findall(f'.//{{{ns["v"]}}}textbox')):
        inner_shapes = tb.findall(f'.//{{{ns["v"]}}}shape')
        tb_shape = tb.getparent()
        if tb_shape is not None and inner_shapes:
            pict_parent = tb_shape.getparent()
            if pict_parent is not None:
                run_parent = pict_parent.getparent()
                if run_parent is not None:
                    for ish in inner_shapes:
                        style = ish.get('style', '')
                        cleaned_style = ';'.join([s for s in style.split(';') if not any(s.strip().startswith(k) for k in ['position', 'margin-left', 'margin-top', 'z-index', 'left', 'top'])])
                        ish.set('style', cleaned_style)
                        new_pict = OxmlElement('w:pict')
                        new_pict.append(ish)
                        run_parent.append(new_pict)
                    run_parent.remove(pict_parent)

    # 3. 对所有残留的 v:shape 统一清除 position:absolute
    for sh in cloned.findall(f'.//{{{ns["v"]}}}shape'):
        style = sh.get('style', '')
        if 'position:absolute' in style:
            cleaned_style = ';'.join([s for s in style.split(';') if not any(s.strip().startswith(k) for k in ['position', 'margin-left', 'margin-top', 'z-index', 'left', 'top'])])
            sh.set('style', cleaned_style)

    # 4. 完整重映射图片、原生图表、外部超链接及 SmartArt 部件关系（跳过页眉/页脚/批注/脚注引用）
    skip_local_names = {
        "headerReference",
        "footerReference",
        "footnoteReference",
        "endnoteReference",
        "commentReference",
    }
    rel_attrs = (
        f'{{{ns["r"]}}}embed',
        f'{{{ns["r"]}}}id',
        f'{{{ns["r"]}}}link',
        f'{{{ns["r"]}}}dm',
        f'{{{ns["r"]}}}lo',
        f'{{{ns["r"]}}}qs',
        f'{{{ns["r"]}}}cs',
    )
    rid_cache = getattr(dst_doc, "_synth_copied_rids", None)
    if rid_cache is None:
        rid_cache = {}
        setattr(dst_doc, "_synth_copied_rids", rid_cache)

    for el in cloned.iter():
        local_name = el.tag.split("}")[-1] if isinstance(el.tag, str) else ""
        if local_name in skip_local_names:
            continue
        for attr in rel_attrs:
            old_rid = el.get(attr)
            if not old_rid:
                continue
            rel = src_doc.part.rels.get(old_rid)
            if rel is None:
                el.attrib.pop(attr, None)
                continue
            cache_key = (id(src_doc.part), old_rid)
            if cache_key in rid_cache:
                el.set(attr, rid_cache[cache_key])
                continue
            if rel.is_external:
                new_rid = dst_doc.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            elif "image" in rel.reltype:
                new_rid, _ = dst_doc.part.get_or_add_image(io.BytesIO(rel.target_part.blob))
            else:
                cloned_part = _clone_opc_part_into_doc(rel.target_part, src_doc, dst_doc)
                new_rid = dst_doc.part.relate_to(cloned_part, rel.reltype, is_external=False)
            rid_cache[cache_key] = new_rid
            el.set(attr, new_rid)

    _prune_broken_chart_containers(cloned)
    return cloned


def _prepare_source_bookmark_remap(
    doc_src: Document,
    target: Document,
    docx_path: Path,
    extra_names=(),
):
    """Prepare collision-safe bookmark names and IDs for one DOCX import.

    Directory-tree rendering imports each source document by cloning its XML
    directly.  Unlike ``PackageImporter``, that path previously left source
    bookmark names untouched, so two valid sources containing the same local
    bookmark (for example ``fig_caption``) produced an invalid merged package.
    The remap is scoped to one source import and is applied consistently to
    every cloned paragraph/table, including simple-field instructions.
    """
    existing_names = {
        marker.get(qn("w:name"))
        for marker in target.element.body.iter(qn("w:bookmarkStart"))
        if marker.get(qn("w:name"))
    }
    source_names = []
    source_ids = []
    source_name_ids = {}
    for marker in doc_src.element.body.iter(qn("w:bookmarkStart")):
        name = marker.get(qn("w:name"))
        marker_id = marker.get(qn("w:id"))
        if name and name not in source_names:
            source_names.append(name)
            if marker_id is not None:
                source_name_ids[name] = marker_id
        if marker_id is not None and marker_id not in source_ids:
            source_ids.append(marker_id)
    for name in extra_names:
        if name and name not in source_names:
            source_names.append(name)

    name_map = {}
    source_token = hashlib.sha256(str(Path(docx_path).resolve()).encode("utf-8")).hexdigest()[:10]
    for index, old_name in enumerate(source_names, 1):
        new_name = old_name
        if new_name in existing_names:
            new_name = f"_SynthBm_{source_token}_{index:02d}"
            while new_name in existing_names:
                index += 1
                new_name = f"_SynthBm_{source_token}_{index:02d}"
        existing_names.add(new_name)
        name_map[old_name] = new_name

    existing_ids = [
        int(marker.get(qn("w:id")))
        for marker in target.element.body.iter(qn("w:bookmarkStart"))
        if (marker.get(qn("w:id")) or "").lstrip("-").isdigit()
    ]
    next_id = max(existing_ids, default=-1) + 1
    id_map = {}
    for old_id in source_ids:
        id_map[old_id] = str(next_id)
        next_id += 1
    name_id_map = {}
    for name in source_names:
        old_id = source_name_ids.get(name)
        if old_id in id_map:
            name_id_map[name] = id_map[old_id]
        else:
            name_id_map[name] = str(next_id)
            next_id += 1
    return name_map, id_map, name_id_map


def _remap_source_bookmarks(element, name_map, id_map):
    """Apply one source import's bookmark and field-reference remap."""
    field_pattern = re.compile(
        r"(\b(?:REF|PAGEREF|STYLEREF)\s+)([^\s\\]+)",
        flags=re.IGNORECASE,
    )
    for item in element.iter():
        if item.tag == qn("w:bookmarkStart"):
            old_id = item.get(qn("w:id"))
            if old_id in id_map:
                item.set(qn("w:id"), id_map[old_id])
            old_name = item.get(qn("w:name"))
            if old_name in name_map:
                item.set(qn("w:name"), name_map[old_name])
        elif item.tag == qn("w:bookmarkEnd"):
            old_id = item.get(qn("w:id"))
            if old_id in id_map:
                item.set(qn("w:id"), id_map[old_id])
        elif item.tag == qn("w:hyperlink"):
            old_name = item.get(qn("w:anchor"))
            if old_name in name_map:
                item.set(qn("w:anchor"), name_map[old_name])
        elif item.tag == qn("w:instrText") and item.text:
            item.text = field_pattern.sub(
                lambda match: match.group(1) + name_map.get(match.group(2), match.group(2)),
                item.text,
            )
        elif item.tag == qn("w:fldSimple"):
            instruction = item.get(qn("w:instr"))
            if instruction:
                item.set(
                    qn("w:instr"),
                    field_pattern.sub(
                        lambda match: match.group(1) + name_map.get(match.group(2), match.group(2)),
                        instruction,
                    ),
                )


def _remap_source_note_references(element, footnote_ids, endnote_ids):
    """Rewrite note references to the IDs allocated in the target package."""
    for reference in element.iter(qn("w:footnoteReference")):
        old_id = reference.get(qn("w:id"))
        if old_id in footnote_ids:
            reference.set(qn("w:id"), footnote_ids[old_id])
    for reference in element.iter(qn("w:endnoteReference")):
        old_id = reference.get(qn("w:id"))
        if old_id in endnote_ids:
            reference.set(qn("w:id"), endnote_ids[old_id])


def append_element_to_body(doc: Document, elem):
    """将 XML 节点插入文档正文尾部，保持分节属性处于最后"""
    body = doc.element.body
    sectPr = body.find(qn('w:sectPr'))
    if sectPr is not None:
        sectPr.addprevious(elem)
    else:
        body.append(elem)


import concurrent.futures
import hashlib
import os
import threading
from typing import Optional, Sequence, Tuple
import numpy as np

# 由构建调度器指定本次运行的缓存位置；延迟创建，避免 import 时写入调用方目录。
CACHE_DIR: Optional[Path] = None


def set_pdf_render_cache_dir(cache_dir: Path):
    """设置 PDF 页渲染缓存目录。"""
    global CACHE_DIR
    CACHE_DIR = Path(cache_dir)
    CACHE_DIR.mkdir(parents=True, exist_ok=True)


def _get_pdf_render_cache_dir() -> Path:
    global CACHE_DIR
    if CACHE_DIR is None:
        configured = os.environ.get("DOCUMENT_SYNTHESIS_CACHE_DIR")
        set_pdf_render_cache_dir(Path(configured) if configured else Path(".cache/pdf_render"))
    return CACHE_DIR


def _build_pdf_cache_stem(
    pdf_path: Path,
    page_idx: int,
    dpi: int = 300,
    sanitize_footer: bool = True,
    crop_whitespace: bool = True,
    format_hash: str = "",
    page_geometry: str = "",
    formatting_strategy: str = "",
    cache_version: str = "v2",
    stat_result: Optional[os.stat_result] = None,
) -> str:
    stat = stat_result or pdf_path.stat()
    key = (
        f"{pdf_path.resolve()}_{stat.st_mtime_ns}_{stat.st_size}_p{page_idx}"
        f"_dpi{dpi}_sf{int(sanitize_footer)}_cw{int(crop_whitespace)}"
        f"_fmt{format_hash}_page{page_geometry}_strategy{formatting_strategy}_{cache_version}"
    )
    return hashlib.md5(key.encode("utf-8")).hexdigest()


def _lookup_cached_page(cache_dir: Path, stem: str) -> Optional[bytes]:
    for ext in (".png", ".jpg"):
        candidate = cache_dir / f"{stem}{ext}"
        if candidate.is_file():
            return candidate.read_bytes()
    return None


def _has_cached_page(cache_dir: Path, stem: str) -> bool:
    return (cache_dir / f"{stem}.png").is_file() or (cache_dir / f"{stem}.jpg").is_file()


def _should_use_jpeg(img: Image.Image) -> bool:
    """对高像素彩色/扫描底纹页面选用高质量 JPEG，对白底黑字公文保持无损 PNG。"""
    if img.width * img.height < 600_000:
        return False
    rgb = img if img.mode == "RGB" else img.convert("RGB")
    arr = np.asarray(rgb)[::4, ::4]
    if arr.ndim != 3 or arr.shape[2] < 3:
        return False
    sample = arr[:, :, :3]
    white_ratio = float((sample.min(axis=2) >= 245).mean())
    color_ratio = float((np.ptp(sample, axis=2) > 15).mean())
    return not (white_ratio >= 0.78 and color_ratio < 0.05)


def _encode_rendered_page(img: Image.Image) -> Tuple[bytes, str]:
    rgb = img if img.mode == "RGB" else img.convert("RGB")
    buf = io.BytesIO()
    if _should_use_jpeg(rgb):
        rgb.save(buf, format="JPEG", quality=91, subsampling=0, optimize=True)
        return buf.getvalue(), ".jpg"
    rgb.save(buf, format="PNG", optimize=False)
    return buf.getvalue(), ".png"


def get_cached_pdf_page_image(
    pdf_path: Path,
    page_idx: int,
    dpi: int = 300,
    sanitize_footer: bool = True,
    crop_whitespace: bool = True,
    cache_version: str = "v2",
    format_hash: str = "",
    page_geometry: str = "",
    formatting_strategy: str = "",
    pdf_doc: Optional[pymupdf.Document] = None,
) -> bytes:
    """基于文件修改状态、页面编号、DPI与清洗策略的哈希缓存，避免不同清洗策略复用错误缓存"""
    cache_dir = _get_pdf_render_cache_dir()
    stem = _build_pdf_cache_stem(
        pdf_path,
        page_idx,
        dpi=dpi,
        sanitize_footer=sanitize_footer,
        crop_whitespace=crop_whitespace,
        format_hash=format_hash,
        page_geometry=page_geometry,
        formatting_strategy=formatting_strategy,
        cache_version=cache_version,
    )
    cached = _lookup_cached_page(cache_dir, stem)
    if cached is not None:
        return cached

    owns_doc = pdf_doc is None
    if owns_doc:
        pdf_doc = pymupdf.open(str(pdf_path))
    try:
        zoom = dpi / 72.0
        mat = pymupdf.Matrix(zoom, zoom)
        page = pdf_doc[page_idx]
        if sanitize_footer:
            PdfPageSanitizer.erase_footer_page_number(page, page_idx)

        pix = page.get_pixmap(matrix=mat, colorspace=pymupdf.csRGB, alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        if crop_whitespace:
            img = PdfPageSanitizer.crop_vertical_whitespace(img)

        data, ext = _encode_rendered_page(img)
    finally:
        if owns_doc:
            pdf_doc.close()

    cache_file = cache_dir / f"{stem}{ext}"
    tmp_file = cache_dir / f"{stem}.{os.getpid()}.{threading.get_ident()}{ext}.tmp"
    try:
        tmp_file.write_bytes(data)
        os.replace(tmp_file, cache_file)
    except Exception:
        try:
            if tmp_file.exists():
                tmp_file.unlink()
        except OSError:
            pass
    return data


def _render_pdf_chunk_worker(task) -> int:
    (
        pdf_path_str,
        page_indices,
        dpi,
        sanitize_footer,
        crop_whitespace,
        format_hash,
        page_geometry,
        formatting_strategy,
        cache_version,
        cache_dir_str,
    ) = task
    set_pdf_render_cache_dir(Path(cache_dir_str))
    pdf_path = Path(pdf_path_str)
    pdf_doc = pymupdf.open(pdf_path_str)
    try:
        for page_idx in page_indices:
            get_cached_pdf_page_image(
                pdf_path,
                page_idx,
                dpi=dpi,
                sanitize_footer=sanitize_footer,
                crop_whitespace=crop_whitespace,
                cache_version=cache_version,
                format_hash=format_hash,
                page_geometry=page_geometry,
                formatting_strategy=formatting_strategy,
                pdf_doc=pdf_doc,
            )
    finally:
        pdf_doc.close()
    return len(page_indices)


def prefetch_pdf_render_tasks(
    items: Sequence[Tuple[Path, Optional[Sequence[int]], int, bool, bool, str, str, str]],
    cache_version: str = "v2",
    max_workers: Optional[int] = None,
) -> int:
    """并行预热多个 PDF 页面的渲染与裁切缓存，已命中缓存的页面直接跳过。"""
    cache_dir = _get_pdf_render_cache_dir()
    chunks = []
    missing_total = 0
    seen_specs = set()

    for pdf_path, page_indices, dpi, sanitize_footer, crop_whitespace, format_hash, page_geometry, formatting_strategy in items:
        if not pdf_path.is_file():
            continue
        stat = pdf_path.stat()
        if page_indices is None:
            doc = pymupdf.open(str(pdf_path))
            try:
                indices = list(range(len(doc)))
            finally:
                doc.close()
        else:
            indices = list(page_indices)
        missing_indices = []
        for idx in indices:
            stem = _build_pdf_cache_stem(
                pdf_path,
                idx,
                dpi=dpi,
                sanitize_footer=sanitize_footer,
                crop_whitespace=crop_whitespace,
                format_hash=format_hash,
                page_geometry=page_geometry,
                formatting_strategy=formatting_strategy,
                cache_version=cache_version,
                stat_result=stat,
            )
            if stem in seen_specs or _has_cached_page(cache_dir, stem):
                continue
            seen_specs.add(stem)
            missing_indices.append(idx)
        if not missing_indices:
            continue
        missing_total += len(missing_indices)
        chunk_size = 4 if len(missing_indices) > 4 else len(missing_indices)
        for start in range(0, len(missing_indices), chunk_size):
            chunks.append((
                str(pdf_path),
                missing_indices[start:start + chunk_size],
                dpi,
                sanitize_footer,
                crop_whitespace,
                format_hash,
                page_geometry,
                formatting_strategy,
                cache_version,
                str(cache_dir),
            ))

    if missing_total < 4 or len(chunks) <= 1:
        return 0

    workers = max_workers or min(8, max(2, os.cpu_count() or 4), len(chunks))
    rendered = 0
    try:
        with concurrent.futures.ProcessPoolExecutor(max_workers=workers) as pool:
            for count in pool.map(_render_pdf_chunk_worker, chunks):
                rendered += count
    except Exception:
        for task in chunks:
            rendered += _render_pdf_chunk_worker(task)
    return rendered


def prefetch_tree_pdf_pages(
    tree: Sequence[Dict[str, Any]],
    source_root: Path,
    resolved_files: Optional[Dict[str, Path]] = None,
    context: Optional[RenderContext] = None,
) -> int:
    """在串联排版前一次性并行预渲染整棵大纲树中缺失缓存的 PDF 页面。"""
    resolved_files = resolved_files or {}
    format_hash = getattr(context.resolved_format, "content_hash", "") if context is not None else ""
    formatting_strategy = getattr(context.formatting_policy, "mode", "") if context is not None else ""
    if context is not None:
        box = context.get_content_box()
        pdf_geometry = f"{box.page_width_twip}x{box.page_height_twip}:{box.content_width_twip}x{box.content_height_twip}"
        pptx_geometry = f"{box.page_width_twip}x{box.page_height_twip}"
    else:
        pdf_geometry = ""
        pptx_geometry = ""

    tasks = []

    def _collect(nodes):
        for node in nodes:
            ntype = node.get("type", "folder")
            rel_file = node.get("file")
            if ntype == "pdf" and rel_file:
                fpath = resolved_files.get(rel_file, source_root / rel_file)
                tasks.append((fpath, None, node.get("pdf_dpi", 300), True, True, format_hash, pdf_geometry, formatting_strategy))
            elif ntype == "pptx" and rel_file:
                fpath = resolved_files.get(rel_file, (source_root / rel_file).with_suffix(".pdf"))
                tasks.append((fpath, None, 300, True, True, format_hash, pptx_geometry, formatting_strategy))
            children = node.get("children")
            if children:
                _collect(children)

    _collect(tree)
    return prefetch_pdf_render_tasks(tasks)


def is_blank_rendered_page(img_bytes: bytes) -> bool:
    """判断渲染后的 PDF 页面图像是否为空白页。"""
    import numpy as np
    with Image.open(io.BytesIO(img_bytes)) as img:
        arr = np.array(img.convert("L"))
    if arr.size == 0:
        return True
    return bool(arr.min() >= 250 or int((arr < 245).sum()) < 15)


def estimate_trailing_headings_height_cm(doc: Document, content_width_cm: float = 15.6) -> float:
    """估算当前页末尾连续标题占用的纵向高度（cm），用于同页图片动态防溢出缩放。"""
    body_children = list(doc.element.body)
    heading_elems = []
    for elem in reversed(body_children):
        tag = elem.tag
        if tag == qn("w:tbl"):
            break
        if tag == qn("w:sectPr"):
            # 文档末尾总带有尾随 <w:sectPr>，尚未遇到本页段落前需跳过；若已采集到标题再遇分节符则停止。
            if heading_elems:
                break
            continue
        if tag != qn("w:p"):
            continue
        if elem.xpath(".//w:drawing | .//w:pict"):
            break
        txt = "".join(t.text or "" for t in elem.iter(qn("w:t"))).strip()
        if not txt:
            if heading_elems:
                break
            continue
        if not elem.xpath(".//w:bookmarkStart"):
            break
        heading_elems.append((elem, txt))
        pPr = elem.find(qn("w:pPr"))
        pb = pPr.find(qn("w:pageBreakBefore")) if pPr is not None else None
        if pb is not None and pb.get(qn("w:val"), "true") not in ("0", "false"):
            break

    if not heading_elems:
        return 0.0

    chars_per_line = max(12.0, content_width_cm * (23.0 / 15.6))
    total_pt = 0.0
    for elem, txt in heading_elems:
        # 预留约 2 个全角字符的首行缩进宽度
        display_len = 2.0 + sum(0.55 if ord(ch) < 128 else 1.0 for ch in txt)
        lines = max(1, int((display_len + chars_per_line - 0.01) // chars_per_line))
        pPr = elem.find(qn("w:pPr"))
        sp = pPr.find(qn("w:spacing")) if pPr is not None else None
        line_pt = int(sp.get(qn("w:line"), 600)) / 20.0 if (sp is not None and sp.get(qn("w:line"))) else 30.0
        before_pt = int(sp.get(qn("w:before"), 200)) / 20.0 if (sp is not None and sp.get(qn("w:before"))) else 10.0
        after_pt = int(sp.get(qn("w:after"), 80)) / 20.0 if (sp is not None and sp.get(qn("w:after"))) else 4.0
        total_pt += lines * line_pt + before_pt + after_pt
    return total_pt / 28.3465


def render_pdf_file(
    doc: Document,
    pdf_path: Path,
    has_headings_on_page: bool = True,
    dpi: int = 300,
    render_context: Optional[RenderContext] = None,
):
    """PDF 页面渲染排版，自动跳过空白页并结合同页标题占用高度自适应缩放"""
    pdf_doc = pymupdf.open(str(pdf_path))
    total_pages = len(pdf_doc)

    page_geometry = ""
    formatting_strategy = ""
    format_hash = ""
    if render_context is not None:
        box = render_context.get_content_box()
        page_geometry = f"{box.page_width_twip}x{box.page_height_twip}:{box.content_width_twip}x{box.content_height_twip}"
        formatting_strategy = getattr(render_context.formatting_policy, "mode", "")
        format_hash = getattr(render_context.resolved_format, "content_hash", "")

    if total_pages >= 4:
        prefetch_pdf_render_tasks([
            (pdf_path, list(range(total_pages)), dpi, True, True, format_hash, page_geometry, formatting_strategy)
        ])

    rendered_pages = []
    for i in range(total_pages):
        img_bytes = get_cached_pdf_page_image(
            pdf_path,
            i,
            dpi=dpi,
            format_hash=format_hash,
            page_geometry=page_geometry,
            formatting_strategy=formatting_strategy,
            pdf_doc=pdf_doc,
        )
        if total_pages > 1 and is_blank_rendered_page(img_bytes):
            continue
        rendered_pages.append((i, img_bytes))

    if not rendered_pages and total_pages > 0:
        img_bytes = get_cached_pdf_page_image(pdf_path, 0, dpi=dpi, pdf_doc=pdf_doc)
        rendered_pages.append((0, img_bytes))

    content_box = render_context.get_content_box() if render_context is not None else None
    heading_h_cm = (
        estimate_trailing_headings_height_cm(
            doc, content_box.content_width_cm if content_box is not None else 15.6
        )
        if has_headings_on_page
        else 0.0
    )

    for idx, (orig_i, img_bytes) in enumerate(rendered_pages):
        img = Image.open(io.BytesIO(img_bytes))
        
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p_img.paragraph_format
        # 不插入独立的换页段落：前一张图恰好占满页面时，独立换页段落会自己
        # 溢出成空白页。将换页属性附在下一张实际图片段落上才是原子操作。
        if idx > 0:
            pf.page_break_before = True
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
        
        w_px, h_px = img.size
        aspect = h_px / w_px
        
        rect = pdf_doc[orig_i].rect
        default_w_cm = content_box.content_width_cm if content_box is not None else (15.6 if rect.width > rect.height else 15.0)
        total_h_cm = content_box.content_height_cm if content_box is not None else 22.0
        
        if idx == 0 and has_headings_on_page:
            if heading_h_cm > 0:
                max_h_cm = max(8.0, min(total_h_cm - 0.3, total_h_cm - heading_h_cm - 0.8))
            else:
                max_h_cm = min(15.5, total_h_cm)
        else:
            max_h_cm = total_h_cm
            
        w_cm = min(default_w_cm, max_h_cm / aspect)
        p_img.add_run().add_picture(io.BytesIO(img_bytes), width=Cm(w_cm))
        
    pdf_doc.close()


def extract_numbering_rules(doc_src: Document) -> Dict[str, Any]:
    """提取源文档中的编号规则（数字列表、项目符号等）"""
    num_info = {}
    try:
        num_part = doc_src.part.numbering_part
    except Exception:
        num_part = None
        
    if num_part is not None:
        root = num_part._element
        abs_map = {}
        for abs_el in root.findall(qn('w:abstractNum')):
            abs_id = abs_el.get(qn('w:abstractNumId'))
            lvl = abs_el.find(qn('w:lvl'))
            if lvl is not None:
                numFmt = lvl.find(qn('w:numFmt')).get(qn('w:val')) if lvl.find(qn('w:numFmt')) is not None else 'decimal'
                lvlText = lvl.find(qn('w:lvlText')).get(qn('w:val')) if lvl.find(qn('w:lvlText')) is not None else '%1.'
                start = int(lvl.find(qn('w:start')).get(qn('w:val'))) if lvl.find(qn('w:start')) is not None else 1
                abs_map[abs_id] = {'fmt': numFmt, 'lvlText': lvlText, 'start': start}
        for num_el in root.findall(qn('w:num')):
            num_id = num_el.get(qn('w:numId'))
            abs_ref = num_el.find(qn('w:abstractNumId')).get(qn('w:val')) if num_el.find(qn('w:abstractNumId')) is not None else None
            if abs_ref in abs_map:
                num_info[num_id] = copy.deepcopy(abs_map[abs_ref])
    return num_info


def format_numbering_prefix(rule: Dict[str, Any], count: int) -> str:
    """根据编号规则与当前序号生成前缀文本（如 '1.  '）"""
    fmt = rule.get('fmt', 'decimal')
    lvlText = rule.get('lvlText', '%1.')
    if fmt == 'decimal':
        s = str(count)
    elif fmt == 'chineseCounting':
        idx = count - 1
        s = CN_NUMS[idx] if 0 <= idx < len(CN_NUMS) else str(count)
    elif fmt == 'upperLetter':
        s = chr(64 + count) if 1 <= count <= 26 else str(count)
    elif fmt == 'decimalEnclosedCircleChinese':
        circles = ['①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧', '⑨', '⑩', '⑪', '⑫', '⑬', '⑭', '⑮', '⑯', '⑰', '⑱', '⑲', '⑳']
        idx = count - 1
        s = circles[idx] if 0 <= idx < len(circles) else str(count)
    else:
        s = str(count)
    res = lvlText.replace('%1', s)
    if not res.endswith(' ') and not res.endswith('\t'):
        res += '  '
    return res


def split_element_by_soft_breaks(p_elem) -> List[Any]:
    """将包含软回车（<w:br/>）的段落拆分成独立的段落，杜绝分散对齐与字符拉伸"""
    soft_brs = [b for b in p_elem.findall('.//' + qn('w:br')) if b.get(qn('w:type')) is None]
    if not soft_brs:
        return [p_elem]
        
    pPr = p_elem.find(qn('w:pPr'))
    
    def make_pPr():
        if pPr is None:
            return None
        cp = copy.deepcopy(pPr)
        ind = cp.find(qn('w:ind'))
        if ind is not None and ind.get(qn('w:hanging')) is not None:
            ind.attrib.pop(qn('w:hanging'), None)
            ind.attrib.pop(qn('w:hangingChars'), None)
        return cp

    new_paragraphs = []
    curr_p = OxmlElement('w:p')
    pPr_clone = make_pPr()
    if pPr_clone is not None:
        curr_p.append(pPr_clone)
    new_paragraphs.append(curr_p)
    
    for child in list(p_elem):
        if child.tag.endswith('pPr'):
            continue
        if child.tag.endswith('r'):
            r_children = list(child)
            rPr = child.find(qn('w:rPr'))
            has_br = any(rc.tag.endswith('br') and rc.get(qn('w:type')) is None for rc in r_children)
            if not has_br:
                curr_p.append(copy.deepcopy(child))
            else:
                curr_r = OxmlElement('w:r')
                if rPr is not None:
                    curr_r.append(copy.deepcopy(rPr))
                for rc in r_children:
                    if rc.tag.endswith('rPr'):
                        continue
                    if rc.tag.endswith('br') and rc.get(qn('w:type')) is None:
                        if len(curr_r) > (1 if rPr is not None else 0):
                            curr_p.append(curr_r)
                        curr_p = OxmlElement('w:p')
                        pPr_clone = make_pPr()
                        if pPr_clone is not None:
                            curr_p.append(pPr_clone)
                        new_paragraphs.append(curr_p)
                        curr_r = OxmlElement('w:r')
                        if rPr is not None:
                            curr_r.append(copy.deepcopy(rPr))
                    else:
                        curr_r.append(copy.deepcopy(rc))
                if len(curr_r) > (1 if rPr is not None else 0):
                    curr_p.append(curr_r)
        else:
            curr_p.append(copy.deepcopy(child))
            
    result = []
    for p in new_paragraphs:
        txt = ''.join([t.text or '' for t in p.findall('.//' + qn('w:t'))]).strip()
        if txt or p.findall('.//' + qn('w:drawing')):
            result.append(p)
    return result or [p_elem]


def inline_numbering_to_paragraph(p_elem, num_info: Dict[str, Any], num_counters: Dict[str, int]):
    """将 Word 自动编号内联为显式文本前缀，杜绝模板间 numbering.xml 映射冲突变成黑圆点"""
    pPr = p_elem.find(qn('w:pPr'))
    if pPr is None:
        return
    numPr = pPr.find(qn('w:numPr'))
    if numPr is None:
        return
    
    numId_el = numPr.find(qn('w:numId'))
    numId = numId_el.get(qn('w:val')) if numId_el is not None else None
    if not numId:
        return
        
    rule = num_info.get(numId, {'fmt': 'decimal', 'lvlText': '%1.', 'start': 1})
    count = num_counters.get(numId, rule.get('start', 1))
    num_counters[numId] = count + 1
    
    prefix = format_numbering_prefix(rule, count)
    pPr.remove(numPr)
    
    tabs = pPr.find(qn('w:tabs'))
    if tabs is not None:
        pPr.remove(tabs)
        
    ind = pPr.find(qn('w:ind'))
    if ind is not None:
        if ind.get(qn('w:hanging')) is not None or ind.get(qn('w:hangingChars')) is not None:
            ind.attrib.pop(qn('w:hanging'), None)
            ind.attrib.pop(qn('w:hangingChars'), None)
        ind.set(qn('w:firstLine'), '480')
        ind.set(qn('w:firstLineChars'), '200')
    else:
        new_ind = parse_xml(f'<w:ind {nsdecls("w")} w:firstLine="480" w:firstLineChars="200"/>')
        pPr.append(new_ind)
        
    first_r = p_elem.find(qn('w:r'))
    prefix_r = OxmlElement('w:r')
    if first_r is not None:
        first_rPr = first_r.find(qn('w:rPr'))
        if first_rPr is not None:
            prefix_r.append(copy.deepcopy(first_rPr))
    prefix_t = OxmlElement('w:t')
    prefix_t.text = prefix
    prefix_t.set(qn('xml:space'), 'preserve')
    prefix_r.append(prefix_t)
    
def sanitize_ole_and_external_links(element):
    """
    清理可能导致 Word 打开时弹窗提示更新外部文件链接的 OLE 对象与外部链接
    1. 将 <w:object> 中的 <o:OLEObject> 移除，并将 <w:object> 转为静态图片容器 <w:pict>，保留其内嵌的预渲染图像快照 (<v:shape><v:imagedata.../>)
    2. 移除任何指向外部工作簿的 LINK/DDE/INCLUDETEXT 域代码，防止 Word 尝试联网/找本地不存在文件
    """
    # 使用 QName/iter 而非带 w: 前缀的 xpath：克隆后的 lxml 元素不一定携带
    # python-docx 的预注册命名空间，带前缀查询会在含 OLE 的真实材料上直接失败。
    for obj in list(element.iter(qn('w:object'))):
        for ole in [item for item in obj.iter() if item.tag.split('}')[-1] == "OLEObject"]:
            parent = ole.getparent()
            if parent is not None:
                parent.remove(ole)
        obj.tag = qn('w:pict')
        
    # 清理 VML shape 上的 o:ole 和 o:gfxdata 外部工作簿引用属性，将其完全脱敏为纯静态图像快照
    for shape in [item for item in element.iter() if item.tag.split('}')[-1] == "shape"]:
        for k in list(shape.attrib.keys()):
            if 'ole' in k.lower() or 'gfxdata' in k.lower():
                shape.attrib.pop(k)
        
    external_field_keywords = ("LINK", "INCLUDETEXT", "DATABASE", "DDE")
    for fld in list(element.iter(qn('w:fldSimple'))):
        instruction = (fld.get(qn('w:instr')) or "").upper()
        if not any(keyword in instruction for keyword in external_field_keywords):
            continue
        parent = fld.getparent()
        if parent is not None:
            idx = parent.index(fld)
            for child in list(fld):
                parent.insert(idx, child)
                idx += 1
            parent.remove(fld)


def create_static_toc_paragraph(title: str, pg_str: str, level: int = 1, fonts: Dict[str, str] = None):
    """构建高保真目录段落（还原源文档的蓝色下划线超链接样式、点号引线、精准页码与规范层级缩进）"""
    fonts = fonts or DEFAULT_FONTS
    font_en = fonts.get("en", "Times New Roman")
    
    if level == 1:
        indent_twips = '0'
        is_bold = True
        font_cn = '宋体'
    elif level == 2:
        indent_twips = '280'
        is_bold = False
        font_cn = '仿宋'
    else:
        indent_twips = '560'
        is_bold = False
        font_cn = '仿宋'

    p = OxmlElement('w:p')
    pPr_xml = f'''<w:pPr {nsdecls("w")}>
        <w:tabs>
            <w:tab w:val="right" w:leader="dot" w:pos="8326"/>
        </w:tabs>
        <w:spacing w:line="240" w:lineRule="auto" w:before="0" w:after="0"/>
        <w:ind w:left="{indent_twips}"/>
    </w:pPr>'''
    p.append(parse_xml(pPr_xml))
    
    # 标题 Run (蓝色单下划线超链接外观)
    r_t = OxmlElement('w:r')
    b_tag = '<w:b/>' if is_bold else ''
    rPr_t = f'''<w:rPr {nsdecls("w")}>
        <w:rFonts w:ascii="{font_en}" w:eastAsia="{font_cn}" w:hAnsi="{font_en}" w:cs="{font_en}"/>
        {b_tag}
        <w:color w:val="0000FF"/>
        <w:sz w:val="24"/>
        <w:szCs w:val="24"/>
        <w:u w:val="single"/>
    </w:rPr>'''
    r_t.append(parse_xml(rPr_t))
    t_el = OxmlElement('w:t')
    t_el.text = title
    r_t.append(t_el)
    p.append(r_t)
    
    # Tab 引导线 Run (黑色无下划线)
    r_tab = OxmlElement('w:r')
    rPr_tab = f'''<w:rPr {nsdecls("w")}>
        <w:rFonts w:ascii="{font_en}" w:eastAsia="宋体" w:hAnsi="{font_en}" w:cs="{font_en}"/>
        <w:color w:val="000000"/>
        <w:sz w:val="24"/>
        <w:szCs w:val="24"/>
    </w:rPr>'''
    r_tab.append(parse_xml(rPr_tab))
    r_tab.append(OxmlElement('w:tab'))
    p.append(r_tab)
    
    # 页码 Run (黑色无下划线)
    r_pg = OxmlElement('w:r')
    r_pg.append(parse_xml(rPr_tab))
    t_pg = OxmlElement('w:t')
    t_pg.text = str(pg_str)
    r_pg.append(t_pg)
    p.append(r_pg)
    
    return p


def _add_embedded_heading_bookmark(paragraph, node: Dict[str, Any]) -> None:
    """在克隆后的原始正文段落内写入目录锚点，不额外生成可见标题。"""
    p_pr = paragraph.find(qn("w:pPr"))
    insert_at = paragraph.index(p_pr) + 1 if p_pr is not None else 0
    bookmark_id = str(node["bm_id"])
    start = parse_xml(
        f'<w:bookmarkStart {nsdecls("w")} w:id="{bookmark_id}" w:name="{node["bookmark_name"]}"/>'
    )
    end = parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="{bookmark_id}"/>')
    paragraph.insert(insert_at, start)
    paragraph.append(end)


def strip_leading_mini_toc(body_elems: List[Any]) -> List[Any]:
    """剥离合并多份子 DOCX 时常见的文档前置旧分项目录/旧封面（第 0 节或前置手工目录段）。"""
    if not body_elems:
        return body_elems

    # 情形 1：文档含前置分节符（第 0 节），且第 0 节含“目录”字样或 TOC 域
    first_sect_idx = None
    for idx, el in enumerate(body_elems):
        if el.tag == qn("w:p"):
            ppr = el.find(qn("w:pPr"))
            if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
                first_sect_idx = idx
                break
    if first_sect_idx is not None and first_sect_idx < len(body_elems) - 1:
        sec0 = body_elems[: first_sect_idx + 1]
        sec0_text = "".join("".join(el.itertext()) for el in sec0)
        sec0_clean = re.sub(r"\s+", "", sec0_text)
        has_toc_field = any(
            "TOC" in (instr.text or "").upper()
            for el in sec0
            for instr in el.iter(qn("w:instrText"))
        )
        if has_toc_field or "目录" in sec0_clean or "目次" in sec0_clean:
            return body_elems[first_sect_idx + 1 :]

    # 情形 2：无分节符但文档开头即为手工“目录”标题 + 若干 toc 样式/带页码点线段落
    start_idx = 0
    while start_idx < len(body_elems):
        el = body_elems[start_idx]
        if el.tag == qn("w:p"):
            txt = "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()
            has_media = el.find(f".//{qn('w:drawing')}") is not None or el.find(f".//{qn('w:pict')}") is not None
            if not txt and not has_media:
                start_idx += 1
                continue
        break

    if start_idx < len(body_elems) and body_elems[start_idx].tag == qn("w:p"):
        first_txt = re.sub(r"\s+", "", "".join(t.text or "" for t in body_elems[start_idx].iter(qn("w:t"))))
        if first_txt in ("目录", "目次"):
            cur = start_idx + 1
            while cur < len(body_elems):
                el = body_elems[cur]
                if el.tag != qn("w:p"):
                    break
                txt_parts = []
                for sub in el.iter():
                    if sub.tag == qn("w:t"):
                        txt_parts.append(sub.text or "")
                    elif sub.tag == qn("w:tab"):
                        txt_parts.append("\t")
                txt = "".join(txt_parts).strip()
                has_media = el.find(f".//{qn('w:drawing')}") is not None or el.find(f".//{qn('w:pict')}") is not None
                if has_media:
                    break
                ppr = el.find(qn("w:pPr"))
                pstyle = ppr.find(qn("w:pStyle")) if ppr is not None else None
                sid = (pstyle.get(qn("w:val")) or "").lower() if pstyle is not None else ""
                is_toc_line = (
                    not txt
                    or sid.startswith("toc")
                    or bool(re.search(r"[\.\u2026·\t]\s*\d+\s*$", txt))
                )
                if is_toc_line:
                    cur += 1
                else:
                    break
            if cur > start_idx + 1:
                return body_elems[cur:]

    return body_elems


def split_mixed_drawing_text_paragraph(p_elem) -> List[Any]:
    """将同时混排图像与实质文字的段落拆分为独立的图像段与文字段，避免图片与下一条标题粘连。"""
    drawings = p_elem.findall(f".//{qn('w:drawing')}") + p_elem.findall(f".//{qn('w:pict')}")
    txt = "".join(t.text or "" for t in p_elem.iter(qn("w:t"))).strip()
    if not drawings or not txt:
        return [p_elem]

    ppr = p_elem.find(qn("w:pPr"))
    result: List[Any] = []
    cur_p = None
    cur_kind = None  # "graphic" | "text"

    def _new_p():
        new_p = OxmlElement("w:p")
        if ppr is not None:
            new_p.append(copy.deepcopy(ppr))
        return new_p

    for child in p_elem:
        if child.tag == qn("w:pPr"):
            continue
        has_g = (
            child.tag in (qn("w:drawing"), qn("w:pict"))
            or child.find(f".//{qn('w:drawing')}") is not None
            or child.find(f".//{qn('w:pict')}") is not None
        )
        c_txt = "".join(t.text or "" for t in child.iter(qn("w:t"))).strip()
        if has_g and c_txt:
            # 同一 run 内混有图与文字：先出图再出字
            g_clone = copy.deepcopy(child)
            for t in list(g_clone.findall(qn("w:t"))):
                g_clone.remove(t)
            t_clone = copy.deepcopy(child)
            for g in list(t_clone.findall(qn("w:drawing"))) + list(t_clone.findall(qn("w:pict"))):
                t_clone.remove(g)
            p_g = _new_p()
            p_g.append(g_clone)
            result.append(p_g)
            p_t = _new_p()
            p_t.append(t_clone)
            result.append(p_t)
            cur_p = None
            cur_kind = None
            continue
        kind = "graphic" if has_g else ("text" if c_txt else cur_kind or "text")
        if cur_p is None or kind != cur_kind:
            cur_p = _new_p()
            result.append(cur_p)
            cur_kind = kind
        cur_p.append(copy.deepcopy(child))

    # 过滤拆后仅余空白的碎片段落
    cleaned = []
    for p in result:
        p_txt = "".join(t.text or "" for t in p.iter(qn("w:t"))).strip()
        p_has_g = p.find(f".//{qn('w:drawing')}") is not None or p.find(f".//{qn('w:pict')}") is not None
        if p_txt or p_has_g:
            cleaned.append(p)
    return cleaned or [p_elem]


def _should_rotate_landscape_ccw(w_px: int, h_px: int, landscape_rotation: str) -> bool:
    if landscape_rotation != "ccw90":
        return False
    ratio = w_px / max(1, h_px)
    return 1.15 < ratio <= 3.6 and h_px >= 200


def normalize_embedded_docx_images(
    doc_src: Document,
    *,
    landscape_rotation: str = "none",
    convert_anchors_to_inline: bool = False,
) -> int:
    """原位规范化源 DOCX 内的嵌入图片：
    1. 烘焙 EXIF Orientation 与 Word <a:xfrm rot="..."/> 旋转至像素（防止侧躺/倒置扫描件）；
    2. 当 landscape_rotation='ccw90' 时，将横向证书/课表逆时针旋转 90° 竖排满幅；
    3. 当 convert_anchors_to_inline=True 时，将浮动 <wp:anchor> 转为内联居中 <wp:inline>。
    返回被转换处理的绘图数量。
    """
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    wp_ns = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    changed = 0
    for drawing in list(doc_src.element.body.iter(qn("w:drawing"))):
        # 1. 可选：将浮动 wp:anchor 转为内联 wp:inline
        if convert_anchors_to_inline:
            anchor = drawing.find(f"{{{wp_ns}}}anchor")
            if anchor is not None:
                inline = OxmlElement("wp:inline")
                for attr in ("distT", "distB", "distL", "distR"):
                    inline.set(attr, anchor.get(attr, "0"))
                for child_name in ("extent", "effectExtent", "docPr", "cNvGraphicFramePr", "graphic"):
                    child = anchor.find(f"{{{wp_ns}}}{child_name}")
                    if child is None and child_name == "graphic":
                        child = anchor.find(f"{{{a_ns}}}graphic")
                    if child is not None:
                        inline.append(copy.deepcopy(child))
                drawing.remove(anchor)
                drawing.append(inline)
                changed += 1

        # 2. 烘焙 EXIF + Word xfrm/@rot 及可选横向 90° CCW 旋转
        blip = drawing.find(f".//{{{a_ns}}}blip")
        if blip is None:
            continue
        rid = blip.get(f"{{{r_ns}}}embed")
        if not rid or rid not in doc_src.part.rels:
            continue
        rel = doc_src.part.rels[rid]
        if rel.is_external or "image" not in rel.reltype:
            continue

        xfrm = drawing.find(f".//{{{a_ns}}}xfrm")
        rot_raw = xfrm.get("rot") if xfrm is not None else None
        word_rot_deg = round(int(rot_raw) / 60000) % 360 if rot_raw and rot_raw.lstrip("-").isdigit() else 0

        try:
            with Image.open(io.BytesIO(rel.target_part.blob)) as im:
                try:
                    exif_ori = int(im.getexif().get(274, 1) or 1)
                except Exception:
                    exif_ori = 1
                needs_exif = exif_ori in (2, 3, 4, 5, 6, 7, 8)
                im_vis = ImageOps.exif_transpose(im) if needs_exif else im.copy()
                if word_rot_deg != 0:
                    im_vis = im_vis.rotate(-word_rot_deg, expand=True)
                vw, vh = im_vis.size
                do_ccw = _should_rotate_landscape_ccw(vw, vh, landscape_rotation)
                if not needs_exif and word_rot_deg == 0 and not do_ccw:
                    continue
                im_final = im_vis.rotate(90, expand=True) if do_ccw else im_vis
                fw, fh = im_final.size
                buf = io.BytesIO()
                if im_final.mode in ("RGBA", "LA", "P"):
                    im_final.save(buf, format="PNG", optimize=False)
                else:
                    out_im = im_final if im_final.mode in ("RGB", "L") else im_final.convert("RGB")
                    out_im.save(buf, format="JPEG", quality=90, subsampling=0, optimize=True)
                new_blob = buf.getvalue()
        except Exception:
            continue

        new_rid, _ = doc_src.part.get_or_add_image(io.BytesIO(new_blob))
        blip.set(f"{{{r_ns}}}embed", new_rid)
        if xfrm is not None and "rot" in xfrm.attrib:
            xfrm.attrib.pop("rot", None)

        # 按最终像素纵横比更新显示尺寸，防止旋转后拉扁/拉伸
        ext = drawing.find(f".//{{{wp_ns}}}extent")
        if ext is not None:
            cx = int(ext.get("cx", "0") or 0)
            cy = int(ext.get("cy", "0") or 0)
            if cx > 0 and cy > 0:
                if (word_rot_deg in (90, 270)) ^ do_ccw:
                    cx, cy = cy, cx
                # 按最终像素比例重算高度，避免变形
                aspect = fw / max(1, fh)
                new_cx = cx
                new_cy = max(1, int(round(new_cx / aspect)))
                ext.set("cx", str(new_cx))
                ext.set("cy", str(new_cy))
                a_ext = xfrm.find(f"{{{a_ns}}}ext") if xfrm is not None else None
                if a_ext is not None:
                    a_ext.set("cx", str(new_cx))
                    a_ext.set("cy", str(new_cy))
        changed += 1
    return changed


def render_docx_file(
    doc: Document,
    docx_path: Path,
    exact_pages: Dict[str, int] = None,
    fonts: Dict[str, str] = None,
    embedded_outline: List[Dict[str, Any]] = None,
    render_context: Optional[RenderContext] = None,
    suppress_first_page_break: bool = False,
    *,
    strip_leading_toc: bool = False,
    split_mixed_img_text: bool = False,
    landscape_rotation: str = "none",
    convert_anchors_to_inline: bool = False,
):
    """Word 文件保真渲染，支持全动态横竖版分节自适应、内部目录高保真还原、跨页表格防护与可选源清理"""
    doc_src = Document(str(docx_path))
    preserve_source_early = _context_is_preserve(render_context)
    if not preserve_source_early and (landscape_rotation != "none" or convert_anchors_to_inline):
        normalize_embedded_docx_images(
            doc_src,
            landscape_rotation=landscape_rotation,
            convert_anchors_to_inline=convert_anchors_to_inline,
        )
    derived_outline = []
    source_assignments = []
    if embedded_outline is None:
        # A directory-tree DOCX node has no explicit outline children, but
        # the source may still contain PAGEREF/REF fields pointing to the
        # deterministic heading anchors produced by RoleMapper.  Materialize
        # those anchors while importing the source so such fields remain
        # closed and measurable in the merged package.
        try:
            from .role_mapper import RoleMapper

            source_assignments, _ = RoleMapper().map_document(docx_path)
            derived_outline = [
                {
                    "source_text": assignment.title_text or "",
                    "bookmark_name": assignment.bookmark_name,
                    "bm_id": assignment.node_ref.element_path,
                }
                for assignment in source_assignments
                if assignment.bookmark_name and assignment.title_text
            ]
        except Exception:
            derived_outline = []
        embedded_outline = derived_outline
    extra_bookmark_names = [
        item.get("bookmark_name")
        for item in (embedded_outline or [])
        if item.get("bookmark_name")
    ]
    source_bookmark_names, source_bookmark_ids, source_bookmark_name_ids = _prepare_source_bookmark_remap(
        doc_src, doc, docx_path, extra_names=extra_bookmark_names
    )
    from .notes_merger import NotesMerger

    source_footnote_ids = NotesMerger.merge_notes(
        doc_src, doc, is_endnote=False, strict_rels=False
    )
    source_endnote_ids = NotesMerger.merge_notes(
        doc_src, doc, is_endnote=True, strict_rels=False
    )
    normalized_outline = []
    for item in embedded_outline or []:
        normalized = dict(item)
        old_name = normalized.get("bookmark_name")
        if old_name:
            normalized["bookmark_name"] = source_bookmark_names.get(old_name, old_name)
            mapped_id = source_bookmark_name_ids.get(old_name)
            if mapped_id is not None:
                normalized["bm_id"] = int(mapped_id)
        normalized_outline.append(normalized)
    embedded_outline = normalized_outline
    if (
        render_context is not None
        and getattr(render_context, "resolved_format", None) is not None
        and getattr(getattr(render_context, "formatting_policy", None), "mode", "restyle") == "restyle"
        and source_assignments
    ):
        # Directory-tree imports use the low-level clone path below, so apply
        # the target role styles to the source package before cloning.  This
        # keeps a restyle build consistent with the docx_document path while
        # preserving the source's inline semantic objects.
        from .style_applier import apply_roles

        apply_roles(
            doc_src,
            {item.node_ref.element_path: item.role for item in source_assignments},
            render_context.resolved_format,
            policy=render_context.formatting_policy,
        )
    style_id_remap = merge_styles_into_doc(doc_src, doc)
    source_sections = list(doc_src.sections)
    preserve_source = _context_is_preserve(render_context)
    preserve_geometry = _context_preserves_geometry(render_context)
    if preserve_geometry and source_sections and doc.sections:
        # 来源边界由 engine 在外层标题写入前创建；这里仅把首节的几何与故事
        # 流绑定到当前目标节，避免把外层标题留在新节之前形成孤行。
        apply_section_spec(doc.sections[-1], source_section=source_sections[0])
        _copy_section_stories(source_sections[0], doc.sections[-1])
    num_info = extract_numbering_rules(doc_src)
    num_counters = {}
    remaining_anchors: Dict[str, List[Dict[str, Any]]] = {}
    for item in embedded_outline or []:
        source_text = item.get("source_text", "").strip()
        if source_text:
            remaining_anchors.setdefault(source_text, []).append(item)

    # 1. 元素分节切片 (依据段落 sectPr 与 body sectPr 自动识别横版/竖版)
    body = doc_src._body._element
    body_children = [el for el in body if el.tag.split('}')[-1] in ('p', 'tbl', 'sdt')]
    if strip_leading_toc and not preserve_source:
        body_children = strip_leading_mini_toc(body_children)

    raw_chunks = []
    current_chunk = []

    for elem in body_children:
        tag = elem.tag.split('}')[-1]
        current_chunk.append(elem)
        if tag == 'p':
            pPr = elem.find(qn('w:pPr'))
            if pPr is not None:
                sectPr = pPr.find(qn('w:sectPr'))
                if sectPr is not None:
                    pgSz = sectPr.find(qn('w:pgSz'))
                    orient = pgSz.get(qn('w:orient')) if pgSz is not None and pgSz.get(qn('w:orient')) else 'portrait'
                    raw_chunks.append((orient, current_chunk))
                    current_chunk = []

    final_sectPr = body.find(qn('w:sectPr'))
    if final_sectPr is not None:
        pgSz = final_sectPr.find(qn('w:pgSz'))
        orient = pgSz.get(qn('w:orient')) if pgSz is not None and pgSz.get(qn('w:orient')) else 'portrait'
    else:
        orient = 'portrait'
    if current_chunk:
        raw_chunks.append((orient, current_chunk))

    # 合并相邻相同朝向的切片
    chunks = []
    for orient, ch_elems in raw_chunks:
        if chunks and chunks[-1][0] == orient:
            chunks[-1][1].extend(ch_elems)
        else:
            chunks.append([orient, list(ch_elems)])

    # 2. 逐切片渲染（全局重编号 wp:docPr/@id 防止跨文件 ID 碰撞）
    next_doc_pr_id = max(
        (
            int(dp.get("id"))
            for dp in doc.element.body.iter(qn("wp:docPr"))
            if (dp.get("id") or "").isdigit()
        ),
        default=0,
    ) + 1

    def _renumber_doc_pr_ids(el) -> None:
        nonlocal next_doc_pr_id
        for dp in el.iter(qn("wp:docPr")):
            dp.set("id", str(next_doc_pr_id))
            next_doc_pr_id += 1

    first_content_element = True
    for chunk_index, (orient, chunk_elems) in enumerate(chunks):
        last_landscape = (
            render_context.last_rendered_landscape
            if render_context is not None else LAST_RENDERED_LANDSCAPE[0]
        )
        need_new_section = False
        if orient == 'landscape' and not last_landscape:
            need_new_section = True
        elif orient == 'portrait' and last_landscape:
            need_new_section = True
            
        if need_new_section:
            sec = doc.add_section(WD_SECTION_START.NEW_PAGE)
            source_section = source_sections[min(chunk_index, len(source_sections) - 1)] if source_sections else None
            if preserve_geometry and source_section is not None:
                apply_section_spec(sec, source_section=source_section)
                _copy_section_stories(source_section, sec)
            elif orient == 'landscape':
                if render_context is not None and render_context.page_spec is not None:
                    from dataclasses import replace
                    base = render_context.page_spec
                    target = replace(base, width_mm=max(base.width_mm, base.height_mm), height_mm=min(base.width_mm, base.height_mm), orientation="landscape")
                    apply_section_spec(sec, target)
                else:
                    sec.orientation = WD_ORIENT.LANDSCAPE
                    sec.page_width = Cm(29.7)
                    sec.page_height = Cm(21.0)
                    sec.top_margin = Cm(2.2)
                    sec.bottom_margin = Cm(2.2)
                    sec.left_margin = Cm(2.8)
                    sec.right_margin = Cm(2.6)
                secPr_land = sec._sectPr
                pgSz = secPr_land.find(qn('w:pgSz'))
                if pgSz is not None and not preserve_geometry:
                    pgSz.set(qn('w:orient'), 'landscape')
                    pgSz.set(qn('w:w'), '16838')
                    pgSz.set(qn('w:h'), '11906')
                pgNumType = secPr_land.find(qn('w:pgNumType'))
                if pgNumType is not None and not preserve_geometry:
                    secPr_land.remove(pgNumType)
                if not preserve_geometry and render_context is not None and render_context.resolved_format:
                    from .style_applier import setup_styled_footer
                    setup_styled_footer(sec, render_context.resolved_format)
                elif not preserve_geometry:
                    setup_footer(sec, font_en='Times New Roman')
                if render_context is not None:
                    render_context.track_landscape(True)
                else:
                    LAST_RENDERED_LANDSCAPE[0] = True
            else:
                if preserve_geometry and source_section is not None:
                    apply_section_spec(sec, source_section=source_section)
                elif render_context is not None and render_context.page_spec is not None:
                    apply_section_spec(sec, render_context.page_spec)
                else:
                    sec.orientation = WD_ORIENT.PORTRAIT
                    sec.page_width = Cm(21.0)
                    sec.page_height = Cm(29.7)
                    apply_standard_page_setup(sec)
                secPr_port = sec._sectPr
                pgSz = secPr_port.find(qn('w:pgSz'))
                if pgSz is not None and not preserve_geometry:
                    pgSz.set(qn('w:orient'), 'portrait')
                    pgSz.set(qn('w:w'), '11906')
                    pgSz.set(qn('w:h'), '16838')
                pgNumType = secPr_port.find(qn('w:pgNumType'))
                if pgNumType is not None and not preserve_geometry:
                    secPr_port.remove(pgNumType)
                if not preserve_geometry and render_context is not None and render_context.resolved_format:
                    from .style_applier import setup_styled_footer
                    setup_styled_footer(sec, render_context.resolved_format)
                elif not preserve_geometry:
                    setup_footer(sec, font_en='Times New Roman')
                if render_context is not None:
                    render_context.track_landscape(False)
                else:
                    LAST_RENDERED_LANDSCAPE[0] = False

        consecutive_empty_p = 0
        has_standalone_cover = is_standalone_cover_doc(docx_path)
        last_elem_was_table = False
        if render_context is not None and doc.sections:
            render_context.current_section = doc.sections[-1]

        for elem in chunk_elems:
            tag = elem.tag.split('}')[-1]
            if tag == 'p':
                base_splits = [elem] if preserve_source else split_element_by_soft_breaks(elem)
                if split_mixed_img_text and not preserve_source:
                    splits = []
                    for candidate in base_splits:
                        splits.extend(split_mixed_drawing_text_paragraph(candidate))
                else:
                    splits = base_splits
                for sp in splits:
                    if not preserve_source:
                        inline_numbering_to_paragraph(sp, num_info, num_counters)
                    txt = ''.join(sp.itertext()).strip()
                    drawings = sp.findall('.//' + qn('w:drawing')) + sp.findall('.//' + qn('w:pict'))
                    brs = sp.findall('.//' + qn('w:br'))
                    has_explicit_page_break = any(br.get(qn('w:type')) == 'page' for br in brs)
                    
                    is_empty = (not txt and not drawings and not has_explicit_page_break)
                    if is_empty and not preserve_source:
                        # 过滤掉连续冗余空段落，但保留含显式分页符 <w:br w:type="page"/> 的段落
                        consecutive_empty_p += 1
                        continue
                    else:
                        consecutive_empty_p = 0
                        # 若是独立封面文档，移除段首多余的无意义软换行符
                        if has_standalone_cover and not preserve_source:
                            for r_node in list(sp.findall(qn('w:r'))):
                                t_node = r_node.find(qn('w:t'))
                                if t_node is not None and t_node.text and t_node.text.strip():
                                    break
                                br_nodes = r_node.findall(qn('w:br'))
                                if br_nodes and (t_node is None or not t_node.text or not t_node.text.strip()):
                                    sp.remove(r_node)
                    
                    # 提取纯净可见文本（包含制表符）
                    part_list = []
                    for n_el in sp.iter():
                        if n_el.tag == qn('w:t'):
                            part_list.append(n_el.text or '')
                        elif n_el.tag == qn('w:tab'):
                            part_list.append('\t')
                    vis_txt = ''.join(part_list).strip()

                    cloned = copy_element_with_rels(sp, doc_src, doc)
                    remap_element_style_ids(cloned, style_id_remap)
                    _renumber_doc_pr_ids(cloned)
                    _remap_source_bookmarks(
                        cloned, source_bookmark_names, source_bookmark_ids
                    )
                    _remap_source_note_references(
                        cloned, source_footnote_ids, source_endnote_ids
                    )
                    pPr_cl = cloned.find(qn('w:pPr'))
                    if pPr_cl is not None:
                        sPr = pPr_cl.find(qn('w:sectPr'))
                        if sPr is not None:
                            pPr_cl.remove(sPr)
                    if suppress_first_page_break and first_content_element and (vis_txt or drawings):
                        # The outer directory-tree heading already establishes
                        # the file boundary. Override a source Heading 1's
                        # inherited page break so heading and first body
                        # content do not create a title-only page.
                        first_ppr = cloned.get_or_add_pPr()
                        first_break = first_ppr.find(qn("w:pageBreakBefore"))
                        if first_break is None:
                            first_break = OxmlElement("w:pageBreakBefore")
                            first_ppr.append(first_break)
                        first_break.set(qn("w:val"), "0")
                        normalize_openxml_element_order(first_ppr, PPR_ORDER)
                        first_content_element = False
                    if not preserve_source:
                        inline_style_properties(cloned, doc_src)

                    # itertext() 会把部分 Word XML 文本重复计入；用前面逐节点提取的可见文本匹配。
                    matching = remaining_anchors.get(vis_txt)
                    if matching:
                        _add_embedded_heading_bookmark(cloned, matching.pop(0))

                    # 清理从源文档继承的孤立 TOC 域符号（防止 Word 报文档损坏）
                    for f_char in cloned.findall('.//' + qn('w:fldChar')):
                        f_type = f_char.get(qn('w:fldCharType')) or f_char.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldCharType')
                        if f_type == 'end':
                            p_parent = f_char.getparent()
                            while p_parent is not None and p_parent.tag != qn('w:p'):
                                p_parent = p_parent.getparent()
                            if p_parent is not None:
                                begins = [fc for fc in p_parent.findall('.//' + qn('w:fldChar')) if (fc.get(qn('w:fldCharType')) == 'begin' or fc.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldCharType') == 'begin')]
                                if not begins:
                                    r_parent = f_char.getparent()
                                    if r_parent is not None:
                                        r_parent.remove(f_char)
                    
                    pPr = cloned.find(qn('w:pPr'))
                    if pPr is not None:
                        if txt and (re.match(r'^[一二三四五六七八九十]+[、\.]', txt) or re.match(r'^（[一二三四五六七八九十]+）', txt)):
                            if pPr.find(qn('w:keepNext')) is None:
                                pPr.append(parse_xml(f'<w:keepNext {nsdecls("w")}/>'))
                        normalize_openxml_element_order(pPr, PPR_ORDER)
                            
                    if not preserve_source:
                        sanitize_ole_and_external_links(cloned)
                    append_element_to_body(doc, cloned)
                    if txt:
                        last_elem_was_table = False

            elif tag in ('tbl', 'sdt'):
                last_elem_was_table = True
                cloned = copy_element_with_rels(elem, doc_src, doc)
                remap_element_style_ids(cloned, style_id_remap)
                _renumber_doc_pr_ids(cloned)
                _remap_source_bookmarks(
                    cloned, source_bookmark_names, source_bookmark_ids
                )
                _remap_source_note_references(
                    cloned, source_footnote_ids, source_endnote_ids
                )
                if suppress_first_page_break and first_content_element:
                    first_content_element = False
                if not preserve_source:
                    inline_style_properties(cloned, doc_src)
                    if render_context is not None:
                        adapt_table_to_content_box(cloned, render_context.get_content_box())
                    if tag == 'tbl':
                        apply_table_pagination_guards(cloned)

                # 严密防御：OpenXML 规定表格所有单元格 (w:tc) 必须包含至少一个块级元素 (w:p)
                for tc_el in cloned.findall('.//' + qn('w:tc')):
                    if len(tc_el.findall(qn('w:p'))) == 0:
                        tc_el.append(parse_xml(f'<w:p {nsdecls("w")}><w:pPr><w:spacing w:line="240" w:lineRule="auto" w:before="0" w:after="0"/></w:pPr></w:p>'))
                if not preserve_source:
                    sanitize_ole_and_external_links(cloned)
                append_element_to_body(doc, cloned)

    missing = [item["title"] for matches in remaining_anchors.values() for item in matches]
    if missing:
        raise RuntimeError(f"内嵌目录标题未能写入书签: {', '.join(missing)}")


def load_normalized_image_for_insertion(
    img_path: Path,
    *,
    landscape_rotation: str = "none",
) -> Tuple[Optional[bytes], Tuple[int, int]]:
    """按 EXIF Orientation 自动转正直插图片，并支持横向证书可选逆时针旋转 90°（landscape_rotation='ccw90'）。"""
    with Image.open(str(img_path)) as im:
        try:
            orientation = int(im.getexif().get(274, 1) or 1)
        except Exception:
            orientation = 1
        needs_exif = orientation in (2, 3, 4, 5, 6, 7, 8)
        transposed = ImageOps.exif_transpose(im) if needs_exif else im
        w_px, h_px = transposed.size
        do_ccw = _should_rotate_landscape_ccw(w_px, h_px, landscape_rotation)
        if not needs_exif and not do_ccw:
            return None, (w_px, h_px)
        final_im = transposed.rotate(90, expand=True) if do_ccw else transposed
        size = final_im.size
        buf = io.BytesIO()
        suffix = img_path.suffix.lower()
        if suffix in (".jpg", ".jpeg"):
            out_img = final_im if final_im.mode in ("RGB", "L") else final_im.convert("RGB")
            out_img.save(buf, format="JPEG", quality=92, subsampling=0, optimize=True)
        else:
            final_im.save(buf, format="PNG", optimize=False)
        return buf.getvalue(), size


def render_image_file(
    doc: Document,
    img_path: Path,
    max_w_cm: Optional[float] = None,
    max_h_cm: Optional[float] = None,
    render_context: Optional[RenderContext] = None,
    *,
    landscape_rotation: str = "none",
):
    """图片居中插入，自动按 EXIF 转正、可选横向证书逆时针旋转 90° 并限制最大宽高"""
    if render_context is not None:
        box = render_context.get_content_box()
        max_w_cm = max_w_cm if max_w_cm is not None else box.content_width_cm
        max_h_cm = max_h_cm if max_h_cm is not None else box.content_height_cm
    else:
        max_w_cm = max_w_cm if max_w_cm is not None else 15.0
        max_h_cm = max_h_cm if max_h_cm is not None else 18.2
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(4)
    pf.space_after = Pt(4)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE

    normalized_bytes, (w_px, h_px) = load_normalized_image_for_insertion(
        img_path,
        landscape_rotation=landscape_rotation,
    )
    ratio = w_px / max(1, h_px)
    source_arg = io.BytesIO(normalized_bytes) if normalized_bytes is not None else str(img_path)

    calc_h = max_w_cm / ratio
    if calc_h > max_h_cm:
        p.add_run().add_picture(source_arg, height=Cm(max_h_cm))
    else:
        p.add_run().add_picture(source_arg, width=Cm(max_w_cm))


def is_standalone_cover_doc(docx_path: Path) -> bool:
    """判断文档是否带有独立封面页（如表格表头、居中大标题等），避免在封面顶部强插冗余大纲文字"""
    try:
        d = Document(str(docx_path))
        if d.tables:
            t0_txt = ''.join(d.tables[0]._element.itertext()).strip()
            if '版本号' in t0_txt:
                return True
        empty_count = 0
        for p in d.paragraphs[:12]:
            txt = p.text.strip()
            if not txt:
                empty_count += 1
            if ('人才培养方案' in txt or '实施方案' in txt) and empty_count >= 3:
                return True
        return False
    except Exception:
        return False


def add_invisible_heading_anchor(doc: Document, node: Dict[str, Any], need_page_break: bool = False):
    """
    针对带有独立封面的子文档，插入零高度书签锚点并处理分页，
    既能使整本大书的目录精准链接与统计页码，又不会在封面顶端破坏原有版式。
    """
    bm_name = node.get("bookmark_name")
    if not bm_name:
        import hashlib
        bm_name = f"_Toc_{hashlib.md5(node.get('title', '').encode('utf-8')).hexdigest()[:8]}"
        node["bookmark_name"] = bm_name
        
    p = doc.add_paragraph()
    if need_page_break:
        p.paragraph_format.page_break_before = True
    pPr = p._element.get_or_add_pPr()
    sp = parse_xml(f'<w:spacing {nsdecls("w")} w:before="0" w:after="0" w:line="0" w:lineRule="exact"/>')
    pPr.append(sp)
    
    from .composition import _next_bookmark_id
    bm_id = _next_bookmark_id(doc)
    bm_start = OxmlElement("w:bookmarkStart")
    bm_start.set(qn("w:id"), str(bm_id))
    bm_start.set(qn("w:name"), str(bm_name))
    bm_end = OxmlElement("w:bookmarkEnd")
    bm_end.set(qn("w:id"), str(bm_id))
    p._element.append(bm_start)
    p._element.append(bm_end)


def render_tree_node(
    doc: Document,
    node: Dict[str, Any],
    source_root: Path,
    is_first_section: bool,
    fonts: Dict[str, str],
    is_first_child: bool = False,
    exact_pages: Dict[str, int] = None,
    render_context: Optional[RenderContext] = None,
):
    """
    递归渲染大纲节点
    使用段落属性 page_break_before 控制换节分页；当节点为首个子节点时，避免分页以便与父标题同页。
    """
    ntype = node.get("type")
    fpath = source_root / node.get("file", "") if node.get("file") else None
    has_cover = (ntype == "docx" and fpath and fpath.exists() and is_standalone_cover_doc(fpath))
    
    need_pb = False
    last_landscape = render_context.last_rendered_landscape if render_context is not None else LAST_RENDERED_LANDSCAPE[0]
    if not is_first_section and not is_first_child and not last_landscape:
        need_pb = True
    if render_context is not None:
        render_context.last_rendered_landscape = False
    else:
        LAST_RENDERED_LANDSCAPE[0] = False
        
    if has_cover:
        add_invisible_heading_anchor(doc, node, need_page_break=need_pb)
    else:
        if render_context is not None and render_context.resolved_format:
            from .style_applier import add_styled_heading
            add_styled_heading(doc, node.get("title", ""), int(node.get("level") or 1), render_context.resolved_format,
                               bookmark_name=node.get("bookmark_name"), bookmark_id=node.get("bm_id"), need_page_break=need_pb)
        else:
            add_heading_paragraph(doc, node, fonts, need_page_break=need_pb)
    
    if ntype == "pdf":
        fpath = source_root / node["file"]
        render_pdf_file(doc, fpath, has_headings_on_page=True, render_context=render_context)
    elif ntype == "docx":
        fpath = source_root / node["file"]
        render_docx_file(
            doc,
            fpath,
            exact_pages=exact_pages,
            fonts=fonts,
            render_context=render_context,
            suppress_first_page_break=True,
        )
    elif ntype == "image":
        fpath = source_root / node["file"]
        render_image_file(doc, fpath, render_context=render_context)
    elif ntype == "folder":
        children = node.get("children", [])
        for idx, child in enumerate(children):
            render_tree_node(doc, child, source_root, is_first_section=False, fonts=fonts, is_first_child=(idx == 0), exact_pages=exact_pages, render_context=render_context)
