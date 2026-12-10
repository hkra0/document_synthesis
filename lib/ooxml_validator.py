# -*- coding: utf-8 -*-
"""OOXML 预检与结构校验门禁 (lib/ooxml_validator.py)。

在将组装后的 DOCX 交给 Microsoft Word 打开前执行毫秒级静态校验，拦截会导致
Word 弹出“打开文件时遇到错误”模态框、Automation 卡死或内容损坏的致命包缺陷：
1. ZIP 容器完整性与全部 XML/RELS 部件语法合法性；
2. word/numbering.xml 中 ECMA-376 CT_Numbering 顺序（abstractNum 必须在 num 之前）；
3. word/styles.xml 中无重复 (type, name) 样式且每种 type 至多一个 default="1"；
4. word/document.xml 中无重复 bookmarkStart/@id 与 wp:docPr/@id；
5. 无缺少 r:id 的损坏图表元素 <c:chart/>；
6. word/document.xml 中 w:pPr / w:sectPr 子元素顺序校验（严格模式全量校验，预检模式拦截致命倒置）。
"""

from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any, List, Optional, Union
import zipfile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from .styles import PPR_ORDER, SECTPR_ORDER, normalize_openxml_element_order

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

_PPR_INDEX = {name: idx for idx, name in enumerate(PPR_ORDER)}
_SECTPR_INDEX = {name: idx for idx, name in enumerate(SECTPR_ORDER)}
_NUMBERING_INDEX = {
    "numPicBullet": 0,
    "abstractNum": 1,
    "num": 2,
    "numIdMacAtCleanup": 3,
}


class OoxmlValidationError(ValueError):
    """DOCX 包未能通过 OOXML 预检门禁时抛出，阻止坏包送入 Microsoft Word。"""


def normalize_document_ooxml_order(document: Any) -> None:
    """规范化内存 Document 对象中所有 w:pPr、w:sectPr 与 numbering.xml 的子元素顺序。"""
    body = document.element.body
    for ppr in body.iter(qn("w:pPr")):
        normalize_openxml_element_order(ppr, PPR_ORDER)
    for sect_pr in body.iter(qn("w:sectPr")):
        normalize_openxml_element_order(sect_pr, SECTPR_ORDER)
    try:
        num_el = document.part.numbering_part.element
    except (KeyError, AttributeError, NotImplementedError):
        num_el = None
    if num_el is not None:
        children = list(num_el)
        sorted_children = sorted(
            children,
            key=lambda c: _NUMBERING_INDEX.get(etree.QName(c).localname, 99),
        )
        if children != sorted_children:
            for c in children:
                num_el.remove(c)
            for c in sorted_children:
                num_el.append(c)


def _check_child_order(
    parent: Any,
    index_map: dict,
    tag_label: str,
    errors: List[str],
    *,
    max_errors: int = 5,
    only_after_tag: Optional[str] = None,
) -> int:
    prev_rank = -1
    prev_name = ""
    seen_trigger = False
    found = 0
    for child in parent:
        if not isinstance(child.tag, str):
            continue
        local = etree.QName(child).localname
        rank = index_map.get(local)
        if rank is None:
            continue
        if only_after_tag is not None:
            if local == only_after_tag:
                seen_trigger = True
            elif seen_trigger and rank < index_map[only_after_tag]:
                found += 1
                if len(errors) < max_errors:
                    errors.append(
                        f"{tag_label} 存在致命子元素倒置: <w:{local}> 出现在 <w:{only_after_tag}> 之后"
                    )
        else:
            if rank < prev_rank:
                found += 1
                if len(errors) < max_errors:
                    errors.append(
                        f"{tag_label} 子元素顺序违反 ECMA-376: <w:{local}> 出现在 <w:{prev_name}> 之后"
                    )
            else:
                prev_rank = rank
                prev_name = local
    return found


def _validate_trees(
    doc_root: Any,
    styles_root: Optional[Any],
    numbering_root: Optional[Any],
    *,
    strict_order: bool = False,
) -> List[str]:
    errors: List[str] = []

    # 1. word/numbering.xml: abstractNum 必须在 num 之前
    if numbering_root is not None:
        tags = [etree.QName(c).localname for c in numbering_root if isinstance(c.tag, str)]
        if "abstractNum" in tags and "num" in tags:
            last_abs = max(i for i, t in enumerate(tags) if t == "abstractNum")
            first_num = tags.index("num")
            if last_abs > first_num:
                errors.append(
                    f"word/numbering.xml 违反 CT_Numbering 顺序: abstractNum (index {last_abs}) 出现在 num (index {first_num}) 之后"
                )

    # 2. word/styles.xml: 无重复 (type, name) 且每种 type 至多一个 default="1"
    if styles_root is not None:
        seen_type_names: dict = {}
        defaults_by_type: Counter = Counter()
        for style in styles_root.findall(f"{{{_W_NS}}}style"):
            sid = style.get(f"{{{_W_NS}}}styleId") or ""
            stype = style.get(f"{{{_W_NS}}}type") or "paragraph"
            if style.get(f"{{{_W_NS}}}default") in ("1", "true"):
                defaults_by_type[stype] += 1
            name_el = style.find(f"{{{_W_NS}}}name")
            if name_el is not None:
                nval = (name_el.get(f"{{{_W_NS}}}val") or "").strip()
                if nval:
                    key = (stype, nval.lower())
                    if key in seen_type_names and seen_type_names[key] != sid:
                        errors.append(
                            f"word/styles.xml 存在重名样式 ({stype}, {nval!r}): styleId={seen_type_names[key]!r} 与 {sid!r}"
                        )
                    else:
                        seen_type_names[key] = sid
        for stype, cnt in sorted(defaults_by_type.items()):
            if cnt > 1:
                errors.append(
                    f"word/styles.xml 中 type={stype!r} 存在 {cnt} 个 w:default='1' 默认样式（允许至多 1 个）"
                )

    # 3. word/document.xml: 唯一 bookmarkStart/@id、唯一 wp:docPr/@id、无损坏 <c:chart/>
    if doc_root is not None:
        bm_ids = [
            el.get(f"{{{_W_NS}}}id")
            for el in doc_root.iter(f"{{{_W_NS}}}bookmarkStart")
            if el.get(f"{{{_W_NS}}}id") is not None
        ]
        dup_bm = [bid for bid, cnt in Counter(bm_ids).items() if cnt > 1]
        if dup_bm:
            errors.append(
                f"word/document.xml 存在 {len(dup_bm)} 个重复书签 w:id（示例: {dup_bm[:5]}）"
            )

        doc_pr_ids = [
            el.get("id")
            for el in doc_root.iter(f"{{{_WP_NS}}}docPr")
            if el.get("id") is not None
        ]
        dup_dp = [did for did, cnt in Counter(doc_pr_ids).items() if cnt > 1]
        if dup_dp:
            errors.append(
                f"word/document.xml 存在 {len(dup_dp)} 个重复 wp:docPr/@id（示例: {dup_dp[:5]}）"
            )

        broken_charts = sum(
            1
            for chart in doc_root.iter(f"{{{_C_NS}}}chart")
            if chart.getparent() is not None
            and chart.getparent().tag == qn("a:graphicData")
            and not chart.get(f"{{{_R_NS}}}id")
        )
        if broken_charts:
            errors.append(
                f"word/document.xml 存在 {broken_charts} 个缺少 r:id 的损坏图表元素 <c:chart/>"
            )

        ppr_errors: List[str] = []
        ppr_bad_count = 0
        for ppr in doc_root.iter(f"{{{_W_NS}}}pPr"):
            ppr_bad_count += _check_child_order(
                ppr,
                _PPR_INDEX,
                "w:pPr",
                ppr_errors,
                only_after_tag=None if strict_order else "rPr",
            )
        if ppr_bad_count:
            errors.append(
                f"word/document.xml 存在 {ppr_bad_count} 处 w:pPr 子元素乱序（示例: {ppr_errors[0]}）"
            )

        if strict_order:
            sect_errors: List[str] = []
            sect_bad_count = 0
            for sect_pr in doc_root.iter(f"{{{_W_NS}}}sectPr"):
                sect_bad_count += _check_child_order(
                    sect_pr, _SECTPR_INDEX, "w:sectPr", sect_errors
                )
            if sect_bad_count:
                errors.append(
                    f"word/document.xml 存在 {sect_bad_count} 处 w:sectPr 子元素乱序（示例: {sect_errors[0]}）"
                )

    return errors


def validate_docx_ooxml(
    source: Union[Path, str, Any],
    *,
    strict_order: bool = False,
) -> List[str]:
    """校验 DOCX 路径或 python-docx Document 对象，返回全部发现的 OOXML 错误列表。"""
    if isinstance(source, (str, Path)):
        path = Path(source)
        if not path.is_file():
            return [f"DOCX 文件不存在: {path}"]
        if path.stat().st_size == 0:
            return [f"DOCX 文件为空（0 字节）: {path.name}"]
        try:
            zf = zipfile.ZipFile(path, "r")
        except (zipfile.BadZipFile, OSError) as exc:
            return [f"DOCX 不是有效 ZIP 包 ({path.name}): {exc}"]

        errors: List[str] = []
        doc_root = styles_root = numbering_root = None
        with zf:
            names = set(zf.namelist())
            if "word/document.xml" not in names:
                return [f"DOCX 缺少必需的 word/document.xml ({path.name})"]
            for name in names:
                if not (name.endswith(".xml") or name.endswith(".rels")):
                    continue
                try:
                    root = etree.fromstring(zf.read(name))
                except etree.XMLSyntaxError as exc:
                    errors.append(f"部件 {name} XML 语法损坏: {exc}")
                    continue
                if name == "word/document.xml":
                    doc_root = root
                elif name == "word/styles.xml":
                    styles_root = root
                elif name == "word/numbering.xml":
                    numbering_root = root
        errors.extend(
            _validate_trees(
                doc_root, styles_root, numbering_root, strict_order=strict_order
            )
        )
        return errors

    # 内存中的 python-docx Document 对象
    doc_root = source.element
    try:
        styles_root = source.part.styles._element
    except Exception:
        styles_root = None
    try:
        numbering_root = source.part.numbering_part.element
    except Exception:
        numbering_root = None
    return _validate_trees(
        doc_root, styles_root, numbering_root, strict_order=strict_order
    )


def assert_valid_docx_ooxml(
    source: Union[Path, str, Any],
    *,
    strict_order: bool = False,
) -> None:
    """若 DOCX 未通过 OOXML 预检则抛出 OoxmlValidationError。"""
    errors = validate_docx_ooxml(source, strict_order=strict_order)
    if errors:
        label = Path(source).name if isinstance(source, (str, Path)) else "assembled-document"
        detail = "; ".join(errors[:5])
        if len(errors) > 5:
            detail += f"（共 {len(errors)} 项错误）"
        raise OoxmlValidationError(f"DOCX OOXML 预检未通过 ({label}): {detail}")
