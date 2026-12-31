# -*- coding: utf-8 -*-
"""原生 Word 可更新目录（Updatable TOC）转换与校验工具。

在常规精确排版收敛后，将静态目录段落替换为 Word 原生 ``{ TOC \\h \\z \\t ... }``
目录内容控件（SDT），并把各层级目录格式写入 ``TOC1..TOC9`` 样式、把正文标题格式
沉淀到对应的 ``SynthAutoTocH*`` 段落样式，使最终 DOCX：
1. 在 Word 中右键目录 → “更新域 / 更新整个目录” 即可自动吸纳新增标题并刷新页码；
2. 视觉效果与原精确静态目录保持高度一致（同字体、字号、加粗、缩进、前导符与行距）；
3. 不带 ``w:dirty="true"`` 与 ``w:updateFields``，用户打开文档时不弹更新域安全提示。
"""

from __future__ import annotations

import copy
import os
import re
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from lxml import etree as ET

from .ooxml_validator import assert_valid_docx_ooxml

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
W = f"{{{W_NS}}}"

UPDATABLE_TOC_ENV = "DOCUMENT_SYNTHESIS_UPDATABLE_TOC"

_TOC_INSTR_RE = re.compile(r"\bTOC\b", re.IGNORECASE)


def updatable_toc_env_enabled() -> bool:
    """检查环境变量是否启用了原生可更新目录模式。"""
    return os.environ.get(UPDATABLE_TOC_ENV, "").strip().lower() in ("1", "true", "yes", "on")


def is_updatable_toc_enabled(
    spec: Optional[Dict[str, Any]],
    *,
    has_content: bool = True,
    draft: bool = False,
) -> bool:
    """判断指定交付物是否应生成 Word 原生可更新目录。

    规则：
    - 草稿模式（``draft=True``）或不含正文的跨文件独立目录不支持自动目录刷新，返回 False；
    - 交付物 ``toc.updatable`` 显式设为 True/False 时优先听从该文档声明；
    - 未显式声明时回退到全局环境变量 ``DOCUMENT_SYNTHESIS_UPDATABLE_TOC``（由 ``--updatable-toc`` 设置）。
    """
    if draft or not has_content:
        return False
    toc_cfg = (spec or {}).get("toc") or {}
    if "updatable" in toc_cfg and toc_cfg["updatable"] is not None:
        return bool(toc_cfg["updatable"])
    return updatable_toc_env_enabled()


def has_native_toc_field(body_or_doc: Any) -> bool:
    """判断文档正文（lxml body 元素或 python-docx Document）是否包含原生 Word TOC 域。"""
    body = body_or_doc.element.body if hasattr(body_or_doc, "element") else body_or_doc
    for instr in body.iter(f"{W}instrText"):
        text = instr.text or ""
        if _TOC_INSTR_RE.search(text) and ("\\o" in text or "\\t" in text or "\\u" in text):
            return True
    for fld in body.iter(f"{W}fldSimple"):
        text = fld.get(f"{W}instr", "")
        if _TOC_INSTR_RE.search(text):
            return True
    return False


def extract_native_toc_entries(body_or_doc: Any) -> List[Tuple[str, str]]:
    """从 Word 已刷新并保存的原生 TOC 域中提取 ``[(标题文本, 页码文本), ...]``。"""
    body = body_or_doc.element.body if hasattr(body_or_doc, "element") else body_or_doc
    in_toc_field = False
    in_toc_result = False
    toc_depth = 0
    entry_paras = []

    for p in body.iter(f"{W}p"):
        p_in_result = in_toc_result
        for el in p.iter():
            tag = el.tag
            if tag == f"{W}fldChar":
                ftype = el.get(f"{W}fldCharType")
                if ftype == "begin":
                    if in_toc_field:
                        toc_depth += 1
                    else:
                        # Look ahead within this paragraph to see if it starts a TOC field
                        # We mark candidate and confirm on instrText
                        toc_depth = 1
                elif ftype == "separate":
                    if in_toc_field and toc_depth == 1:
                        in_toc_result = True
                        p_in_result = True
                elif ftype == "end":
                    if in_toc_field:
                        if toc_depth <= 1:
                            in_toc_field = False
                            in_toc_result = False
                            toc_depth = 0
                        else:
                            toc_depth -= 1
                    else:
                        toc_depth = 0
            elif tag == f"{W}instrText" and not in_toc_field and toc_depth == 1:
                if _TOC_INSTR_RE.search(el.text or ""):
                    in_toc_field = True
        if p_in_result:
            entry_paras.append(p)

    results: List[Tuple[str, str]] = []
    for p in entry_paras:
        before_tab: List[str] = []
        after_tab: List[str] = []
        seen_tab = False
        # Skip instrText nodes; only collect visible <w:t> text before and after the tab
        for el in p.iter():
            if el.tag == f"{W}tab":
                seen_tab = True
            elif el.tag == f"{W}t" and el.text:
                if seen_tab:
                    after_tab.append(el.text)
                else:
                    before_tab.append(el.text)
        title = "".join(before_tab).strip()
        page = "".join(after_tab).strip()
        if title and page:
            results.append((title, page))
    return results


def _make_el(tag: str, attrs: Optional[Dict[str, str]] = None, text: Optional[str] = None):
    el = ET.Element(f"{W}{tag}")
    if attrs:
        for k, v in attrs.items():
            if k == "xml:space":
                el.set(f"{{{XML_NS}}}space", v)
            else:
                el.set(f"{W}{k}", v)
    if text is not None:
        el.text = text
    return el


def _upsert_style(styles_root, style_id: str, style_el) -> None:
    for st in list(styles_root.findall(f"{W}style")):
        if st.get(f"{W}styleId") == style_id:
            styles_root.remove(st)
    styles_root.append(style_el)


def _extract_p_toc_profile(p) -> Tuple[Any, ...]:
    """提取静态目录段落的视觉格式签名（用于去重映射到 TOC1..TOC9）。"""
    ppr = p.find(f"{W}pPr")
    ind = ppr.find(f"{W}ind") if ppr is not None else None
    sp = ppr.find(f"{W}spacing") if ppr is not None else None
    tabs = ppr.find(f"{W}tabs") if ppr is not None else None
    tab = tabs.find(f"{W}tab") if tabs is not None else None

    r = p.find(f".//{W}r")
    rpr = r.find(f"{W}rPr") if r is not None else None
    rfonts = rpr.find(f"{W}rFonts") if rpr is not None else None
    b_el = rpr.find(f"{W}b") if rpr is not None else None
    color_el = rpr.find(f"{W}color") if rpr is not None else None
    sz_el = rpr.find(f"{W}sz") if rpr is not None else None

    is_bold = b_el is not None and b_el.get(f"{W}val", "1") not in ("0", "false")
    return (
        ind.get(f"{W}left", "0") if ind is not None else "0",
        ind.get(f"{W}right", "0") if ind is not None else "0",
        ind.get(f"{W}firstLine", "0") if ind is not None else "0",
        sp.get(f"{W}before", "0") if sp is not None else "0",
        sp.get(f"{W}after", "0") if sp is not None else "0",
        sp.get(f"{W}line", "360") if sp is not None else "360",
        sp.get(f"{W}lineRule", "exact") if sp is not None else "exact",
        tab.get(f"{W}pos", "8958") if tab is not None else "8958",
        tab.get(f"{W}leader", "dot") if tab is not None else "dot",
        rfonts.get(f"{W}ascii", "Times New Roman") if rfonts is not None else "Times New Roman",
        rfonts.get(f"{W}eastAsia", "宋体") if rfonts is not None else "宋体",
        sz_el.get(f"{W}val", "28") if sz_el is not None else "28",
        color_el.get(f"{W}val", "000000") if color_el is not None else "000000",
        is_bold,
    )


def _extract_body_heading_rpr(p) -> Tuple[str, str, str, str, bool]:
    """提取正文标题首个有内容 run 的字符样式签名。"""
    for r in p.findall(f"{W}r"):
        rpr = r.find(f"{W}rPr")
        if rpr is None:
            continue
        rfonts = rpr.find(f"{W}rFonts")
        b_el = rpr.find(f"{W}b")
        color_el = rpr.find(f"{W}color")
        sz_el = rpr.find(f"{W}sz")
        return (
            rfonts.get(f"{W}ascii", "Times New Roman") if rfonts is not None else "Times New Roman",
            rfonts.get(f"{W}eastAsia", "黑体") if rfonts is not None else "黑体",
            sz_el.get(f"{W}val", "28") if sz_el is not None else "28",
            color_el.get(f"{W}val", "000000") if color_el is not None else "000000",
            b_el is not None and b_el.get(f"{W}val", "1") not in ("0", "false"),
        )
    return ("Times New Roman", "黑体", "28", "000000", True)


def _build_toc_style_el(toc_level: int, profile: Tuple[Any, ...]):
    (
        left_ind, right_ind, first_line, before, after, line, line_rule,
        tab_pos, tab_leader, ascii_font, ea_font, sz, color, is_bold,
    ) = profile
    style_id = f"TOC{toc_level}"
    name = f"toc {toc_level}"
    b_xml = "<w:b/><w:bCs/>" if is_bold else '<w:b w:val="0"/><w:bCs w:val="0"/>'
    xml = f"""
    <w:style xmlns:w="{W_NS}" w:type="paragraph" w:styleId="{style_id}">
      <w:name w:val="{name}"/>
      <w:basedOn w:val="Normal"/>
      <w:next w:val="Normal"/>
      <w:uiPriority w:val="39"/>
      <w:unhideWhenUsed/>
      <w:pPr>
        <w:tabs>
          <w:tab w:val="right" w:leader="{tab_leader}" w:pos="{tab_pos}"/>
        </w:tabs>
        <w:overflowPunct w:val="0"/>
        <w:spacing w:before="{before}" w:after="{after}" w:line="{line}" w:lineRule="{line_rule}"/>
        <w:ind w:left="{left_ind}" w:right="{right_ind}" w:firstLine="{first_line}"/>
        <w:jc w:val="left"/>
      </w:pPr>
      <w:rPr>
        <w:rFonts w:ascii="{ascii_font}" w:hAnsi="{ascii_font}" w:eastAsia="{ea_font}" w:cs="{ascii_font}"/>
        {b_xml}
        <w:color w:val="{color}"/>
        <w:sz w:val="{sz}"/>
        <w:szCs w:val="{sz}"/>
      </w:rPr>
    </w:style>
    """
    return ET.fromstring(xml)


def _build_body_heading_style_el(
    style_id: str,
    name: str,
    outline_lvl: int,
    rpr_sig: Tuple[str, str, str, str, bool],
):
    ascii_font, ea_font, sz, color, is_bold = rpr_sig
    b_xml = "<w:b/><w:bCs/>" if is_bold else '<w:b w:val="0"/><w:bCs w:val="0"/>'
    xml = f"""
    <w:style xmlns:w="{W_NS}" w:type="paragraph" w:styleId="{style_id}">
      <w:name w:val="{name}"/>
      <w:basedOn w:val="Normal"/>
      <w:next w:val="Normal"/>
      <w:qFormat/>
      <w:pPr>
        <w:keepNext/>
        <w:keepLines/>
        <w:outlineLvl w:val="{outline_lvl}"/>
      </w:pPr>
      <w:rPr>
        <w:rFonts w:ascii="{ascii_font}" w:hAnsi="{ascii_font}" w:eastAsia="{ea_font}" w:cs="{ascii_font}"/>
        {b_xml}
        <w:color w:val="{color}"/>
        <w:sz w:val="{sz}"/>
        <w:szCs w:val="{sz}"/>
      </w:rPr>
    </w:style>
    """
    return ET.fromstring(xml)


def _build_toc_sdt(
    style_level_pairs: Sequence[Tuple[str, int]],
    links_mode: str = "internal",
    default_font_ea: str = "宋体",
    default_sz: str = "28",
):
    t_arg = ",".join(f"{name},{lvl}" for name, lvl in style_level_pairs)
    h_switch = "\\h " if links_mode == "internal" else ""
    instr = f' TOC {h_switch}\\z \\t "{t_arg}" '
    xml = f"""
    <w:sdt xmlns:w="{W_NS}">
      <w:sdtPr>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="{default_font_ea}" w:cs="Times New Roman"/>
          <w:color w:val="000000"/>
          <w:sz w:val="{default_sz}"/>
          <w:szCs w:val="{default_sz}"/>
        </w:rPr>
        <w:id w:val="947261835"/>
        <w:docPartObj>
          <w:docPartGallery w:val="Table of Contents"/>
          <w:docPartUnique/>
        </w:docPartObj>
      </w:sdtPr>
      <w:sdtContent>
        <w:p>
          <w:pPr>
            <w:pStyle w:val="TOC1"/>
          </w:pPr>
          <w:r>
            <w:fldChar w:fldCharType="begin"/>
          </w:r>
          <w:r>
            <w:instrText xml:space="preserve">{instr}</w:instrText>
          </w:r>
          <w:r>
            <w:fldChar w:fldCharType="separate"/>
          </w:r>
          <w:r>
            <w:t>请右键点击此处选择“更新域”以生成目录。</w:t>
          </w:r>
          <w:r>
            <w:fldChar w:fldCharType="end"/>
          </w:r>
        </w:p>
      </w:sdtContent>
    </w:sdt>
    """
    return ET.fromstring(xml)


def _max_bookmark_id(doc_root) -> int:
    max_id = 0
    for bm in doc_root.iter(f"{W}bookmarkStart"):
        raw = bm.get(f"{W}id")
        if raw and raw.isdigit():
            max_id = max(max_id, int(raw))
    return max_id


def convert_docx_to_updatable_toc(
    docx_path: Path,
    *,
    links_mode: str = "internal",
) -> Dict[str, Any]:
    """将已完成静态目录装配的 DOCX 原地转换为 Word 原生可更新目录结构。

    不调用 Word；调用方随后需通过 ``office_backend.update_toc(docx_path, pdf_path)``
    在 Word 中静默刷新目录缓存。
    """
    docx_path = Path(docx_path)
    with zipfile.ZipFile(docx_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    doc_root = ET.fromstring(entries["word/document.xml"])
    styles_root = ET.fromstring(entries["word/styles.xml"])
    body = doc_root.find(f"{W}body")
    children = list(body)

    # 1. 找到全部静态目录条目段落（带 _Synth_entry_XXXXX 书签）
    toc_indices: List[int] = []
    toc_entry_anchors: List[Optional[str]] = []
    for idx, ch in enumerate(children):
        if ch.tag != f"{W}p":
            continue
        has_entry = any(
            (bm.get(f"{W}name") or "").startswith("_Synth_entry_")
            for bm in ch.iter(f"{W}bookmarkStart")
        )
        if has_entry:
            toc_indices.append(idx)
            link = ch.find(f".//{W}hyperlink")
            toc_entry_anchors.append(link.get(f"{W}anchor") if link is not None else None)

    if not toc_indices:
        return {"converted": False, "reason": "no_static_toc_entries"}

    # 2. 建立书签名 → 正文段落索引，匹配每条目录对应的正文标题
    bookmark_to_para: Dict[str, Any] = {}
    for p in body.findall(f"{W}p"):
        for bm in p.findall(f"{W}bookmarkStart"):
            name = bm.get(f"{W}name")
            if name:
                bookmark_to_para[name] = p

    outline_paras = [
        p for p in body.findall(f"{W}p")
        if p.find(f"{W}pPr") is not None and p.find(f"{W}pPr").find(f"{W}outlineLvl") is not None
    ]

    matched_headings: List[Any] = []
    for pos, anchor in enumerate(toc_entry_anchors):
        target = bookmark_to_para.get(anchor) if anchor else None
        if target is None and pos < len(outline_paras):
            target = outline_paras[pos]
        if target is None:
            return {"converted": False, "reason": f"unmatched_heading_at_{pos}"}
        matched_headings.append(target)

    # 3. 收集非条目类的 _Synth_* 边界书签（如 _Synth_toc / _Synth_part_toc / _Synth_part_toc_end）与末尾 sectPr
    preserved_start_bms: List[str] = []
    preserved_end_bms: List[str] = []
    trailing_sect_pr = None

    for pos_in_toc, idx in enumerate(toc_indices):
        p = children[idx]
        for bm in p.findall(f"{W}bookmarkStart"):
            bname = bm.get(f"{W}name", "")
            if not bname or bname.startswith("_Synth_entry_"):
                continue
            if bname.endswith("_end") or pos_in_toc == len(toc_indices) - 1:
                if bname not in preserved_end_bms:
                    preserved_end_bms.append(bname)
            else:
                if bname not in preserved_start_bms:
                    preserved_start_bms.append(bname)
        ppr = p.find(f"{W}pPr")
        if ppr is not None:
            spr = ppr.find(f"{W}sectPr")
            if spr is not None:
                trailing_sect_pr = copy.deepcopy(spr)

    # 4. 为每一种 (toc_profile, body_outline_lvl, body_rpr) 分配唯一的 TOC 级别 (1..9) 和标题样式
    # 先按 toc_profile 分配 TOC1..TOC9（最多 9 级，超出则复用最近似级别）
    toc_profile_to_lvl: Dict[Tuple[Any, ...], int] = {}
    heading_key_to_style: Dict[Tuple[int, int, Tuple[str, str, str, str, bool]], Tuple[str, str]] = {}
    style_level_pairs: List[Tuple[str, int]] = []

    assignments: List[Tuple[Any, str]] = []
    for idx, heading_p in zip(toc_indices, matched_headings):
        toc_p = children[idx]
        toc_prof = _extract_p_toc_profile(toc_p)
        if toc_prof not in toc_profile_to_lvl:
            next_lvl = len(toc_profile_to_lvl) + 1
            if next_lvl > 9:
                next_lvl = 9
            toc_profile_to_lvl[toc_prof] = next_lvl
        toc_lvl = toc_profile_to_lvl[toc_prof]

        h_ppr = heading_p.find(f"{W}pPr")
        out_el = h_ppr.find(f"{W}outlineLvl") if h_ppr is not None else None
        out_lvl = int(out_el.get(f"{W}val", "0")) if out_el is not None else max(0, toc_lvl - 1)
        h_rpr_sig = _extract_body_heading_rpr(heading_p)

        h_key = (toc_lvl, out_lvl, h_rpr_sig)
        if h_key not in heading_key_to_style:
            seq = len(heading_key_to_style) + 1
            sid = f"SynthAutoTocH{seq}"
            sname = f"Synth Auto TOC Heading {seq}"
            heading_key_to_style[h_key] = (sid, sname)
            style_level_pairs.append((sname, toc_lvl))
            _upsert_style(
                styles_root,
                sid,
                _build_body_heading_style_el(sid, sname, out_lvl, h_rpr_sig),
            )
        sid, _ = heading_key_to_style[h_key]
        assignments.append((heading_p, sid))

    # 写入 TOC1..TOCN 样式
    for prof, lvl in toc_profile_to_lvl.items():
        _upsert_style(styles_root, f"TOC{lvl}", _build_toc_style_el(lvl, prof))

    # 更新正文标题样式并剥离冗余直接 run rPr（防止 Word 将正文黑体加粗复制到非加粗目录层）
    for heading_p, sid in assignments:
        h_ppr = heading_p.find(f"{W}pPr")
        if h_ppr is None:
            h_ppr = _make_el("pPr")
            heading_p.insert(0, h_ppr)
        pstyle = h_ppr.find(f"{W}pStyle")
        if pstyle is None:
            h_ppr.insert(0, _make_el("pStyle", {"val": sid}))
        else:
            pstyle.set(f"{W}val", sid)
        for r in heading_p.findall(f"{W}r"):
            rpr = r.find(f"{W}rPr")
            if rpr is not None:
                r.remove(rpr)

    # 5. 移除原静态目录段落并插入原生 Word TOC SDT（不带 w:dirty="true"）
    first_toc_idx = toc_indices[0]
    for idx in reversed(toc_indices):
        body.remove(children[idx])

    next_bm_id = _max_bookmark_id(doc_root) + 1
    first_prof = next(iter(toc_profile_to_lvl.keys()))
    toc_sdt = _build_toc_sdt(
        style_level_pairs,
        links_mode=links_mode,
        default_font_ea=first_prof[10],
        default_sz=first_prof[11],
    )

    insert_items = []
    if preserved_start_bms:
        # 把 _Synth_part_toc 挂在目录前一个段落（通常是“目 录”），避免多出空行
        prev_el = body[first_toc_idx - 1] if first_toc_idx > 0 else None
        if prev_el is not None and prev_el.tag == f"{W}p":
            for bname in preserved_start_bms:
                bid = str(next_bm_id)
                next_bm_id += 1
                prev_el.append(_make_el("bookmarkStart", {"id": bid, "name": bname}))
                prev_el.append(_make_el("bookmarkEnd", {"id": bid}))
        else:
            sdt_p = toc_sdt.find(f".//{W}p")
            for bname in preserved_start_bms:
                bid = str(next_bm_id)
                next_bm_id += 1
                sdt_p.insert(1, _make_el("bookmarkStart", {"id": bid, "name": bname}))
                sdt_p.append(_make_el("bookmarkEnd", {"id": bid}))

    insert_items.append(toc_sdt)

    if trailing_sect_pr is not None or preserved_end_bms:
        # 复用紧跟其后的纯 sectPr 段落，或者新建极窄段落承载 sectPr 与 _Synth_part_toc_end
        next_el = body[first_toc_idx] if first_toc_idx < len(body) else None
        reused_next = (
            trailing_sect_pr is None
            and next_el is not None
            and next_el.tag == f"{W}p"
            and next_el.find(f"{W}pPr") is not None
            and next_el.find(f"{W}pPr").find(f"{W}sectPr") is not None
        )
        if reused_next:
            for bname in preserved_end_bms:
                bid = str(next_bm_id)
                next_bm_id += 1
                next_el.append(_make_el("bookmarkStart", {"id": bid, "name": bname}))
                next_el.append(_make_el("bookmarkEnd", {"id": bid}))
        else:
            sb_p = _make_el("p")
            sb_ppr = _make_el("pPr")
            sb_ppr.append(_make_el("spacing", {"before": "0", "after": "0", "line": "20", "lineRule": "exact"}))
            if trailing_sect_pr is not None:
                sb_ppr.append(trailing_sect_pr)
            sb_p.append(sb_ppr)
            for bname in preserved_end_bms:
                bid = str(next_bm_id)
                next_bm_id += 1
                sb_p.append(_make_el("bookmarkStart", {"id": bid, "name": bname}))
                sb_p.append(_make_el("bookmarkEnd", {"id": bid}))
            insert_items.append(sb_p)

    for offset, item in enumerate(insert_items):
        body.insert(first_toc_idx + offset, item)

    entries["word/styles.xml"] = ET.tostring(styles_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    entries["word/document.xml"] = ET.tostring(doc_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    with zipfile.ZipFile(docx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    assert_valid_docx_ooxml(docx_path, strict_order=True)
    return {
        "converted": True,
        "entry_count": len(toc_indices),
        "toc_levels": len(toc_profile_to_lvl),
        "heading_styles": len(heading_key_to_style),
    }
