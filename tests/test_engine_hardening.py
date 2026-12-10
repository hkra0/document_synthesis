# -*- coding: utf-8 -*-
"""引擎加固与多源印证材料能力回归测试 (tests/test_engine_hardening.py)。

覆盖 P0 致命缺陷修复、P1 规范/版式/QA 缺陷修复与新增高价值排版能力：
- P0-1: copy_element_with_rels 完整克隆原生 <c:chart> 及级联部件、保留外部超链接、剪枝损坏图表
- P0-2: PackageImporter._init_numbering 遵循 ECMA-376 CT_Numbering 顺序 + v3 大正文反向前插
- P0-3: WPS 数字 styleId 重名/多默认样式去重与段落样式引用重映射
- P0-4: docx_outline (add_heading_before_content=False) 书签 ID 零碰撞且无冗余空锚段
- P0-5: add_styled_toc_entry XML 特殊字符转义 (< > &) 与右侧走廊 / overflowPunct=0
- P0-6: 0 字节 / 损坏 DOCX 报错含文件名、--diagnose 容错与 explicit_tree 跳过未引用空文件
- P0-7: OOXML 预检门禁与 MacAppleScriptBackend 打开 Word 前拦截坏包
- P1-1..P1-7: keepNext 顺序、docPr 全局唯一、空段分页符保留、纯图段免套正文缩进、全角破折号页脚、cm 单位
- 新增能力: 双面镜像页码 (mirror + em_dash_number)、多行目录抬头、表格 cantSplit/tblHeader、
  旧分项目录剥离、图文混排拆分、横向证书逆时针 90° 旋转、浮动图转内联、docx_outline 样式/大纲级过滤
"""

import io
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches
from lxml import etree
from PIL import Image
import pymupdf

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from lib.build_plan import prepare_project_build
from lib.composition import append_toc, assemble_document, normalize_body_sections
from lib.config import ConfigError, ProjectConfig
from lib.docx_inspector import inspect_docx
from lib.engine import render_tree_node_recursive
from lib.format_resolver import resolve_format_package
from lib.format_schema import FormattingPolicy, LengthValue
from lib.office.base import BackendStatus, OfficeBackendError
from lib.office.mac_applescript import MacAppleScriptBackend
from lib.ooxml_validator import (
    OoxmlValidationError,
    assert_valid_docx_ooxml,
    validate_docx_ooxml,
)
from lib.package_importer import PackageImporter, validate_relationship_closure
from lib.pagination import extract_pdf_page_labels, inspect_document
from lib.qa import run_qa_assertions
from lib.renderers import (
    copy_element_with_rels,
    load_normalized_image_for_insertion,
    normalize_embedded_docx_images,
    render_docx_file,
    split_mixed_drawing_text_paragraph,
    strip_leading_mini_toc,
)
from lib.source_diagnostics import _match_heading_numbering, analyze_docx_file
from lib.source_strategies import build_outline
from lib.style_applier import (
    add_styled_toc_entry,
    apply_roles,
    setup_styled_footer,
)
from lib.styles import (
    DEFAULT_FONTS,
    PPR_ORDER,
    merge_styles_into_doc,
    remap_element_style_ids,
)

_C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_CHART_RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
_PKG_RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"


def _png_bytes(size=(40, 30), color=(40, 120, 200)) -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, format="PNG")
    return buf.getvalue()


def _attach_synthetic_chart(doc: Document, *, include_external_xlsx: bool = True) -> None:
    """向文档附加一个符合 ECMA-376 规范的原生 <c:chart>（含合法 pieChart 数据缓存，可选附带嵌入包关系）。"""
    ext_data_xml = '<c:externalData r:id="rId1"/>' if include_external_xlsx else ""
    chart_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<c:chartSpace xmlns:c="{_C_NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{_R_NS}">'
        '<c:roundedCorners val="0"/>'
        '<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>'
        '<c:pieChart><c:varyColors val="1"/>'
        '<c:ser><c:idx val="0"/><c:order val="0"/>'
        '<c:cat><c:strLit><c:ptCount val="2"/>'
        '<c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt>'
        '</c:strLit></c:cat>'
        '<c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="2"/>'
        '<c:pt idx="0"><c:v>60</c:v></c:pt><c:pt idx="1"><c:v>40</c:v></c:pt>'
        '</c:numLit></c:val>'
        '</c:ser></c:pieChart>'
        '</c:plotArea><c:plotVisOnly val="1"/></c:chart>'
        f'{ext_data_xml}'
        '</c:chartSpace>'
    ).encode("utf-8")
    chart_part = Part(
        PackURI("/word/charts/chart1.xml"),
        "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
        chart_xml,
        doc.part.package,
    )
    if include_external_xlsx:
        excel_part = Part(
            PackURI("/word/embeddings/ChartData1.xlsx"),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            b"PK\x03\x04dummy-xlsx-payload",
            doc.part.package,
        )
        chart_part.rels.add_relationship(_PKG_RT, excel_part, "rId1", is_external=False)
    chart_rid = doc.part.relate_to(chart_part, _CHART_RT, is_external=False)

    p = doc.add_paragraph()
    p._p.append(parse_xml(
        f'<w:r {nsdecls("w", "wp", "a")} xmlns:c="{_C_NS}" xmlns:r="{_R_NS}">'
        '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
        '<wp:extent cx="3000000" cy="2000000"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:docPr id="1" name="Chart 1"/>'
        '<wp:cNvGraphicFramePr/>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        f'<c:chart r:id="{chart_rid}"/>'
        '</a:graphicData></a:graphic>'
        '</wp:inline></w:drawing></w:r>'
    ))


def _make_wps_style_doc() -> Document:
    """构造带 WPS 数字 styleId（1=Normal, 11=Default Paragraph Font）及重复默认标记的源文档。"""
    doc = Document()
    styles_el = doc.part.styles._element
    for s in list(styles_el.findall(qn("w:style"))):
        styles_el.remove(s)
    styles_el.append(parse_xml(
        f'<w:style {nsdecls("w")} w:type="paragraph" w:default="1" w:styleId="1">'
        '<w:name w:val="Normal"/><w:qFormat/>'
        '</w:style>'
    ))
    styles_el.append(parse_xml(
        f'<w:style {nsdecls("w")} w:type="character" w:default="1" w:styleId="11">'
        '<w:name w:val="Default Paragraph Font"/><w:semiHidden/>'
        '</w:style>'
    ))
    styles_el.append(parse_xml(
        f'<w:style {nsdecls("w")} w:type="paragraph" w:styleId="CustomWps">'
        '<w:name w:val="Custom Wps Heading"/><w:basedOn w:val="1"/>'
        '</w:style>'
    ))
    p = doc.add_paragraph("WPS 源段落")
    ppr = p._p.get_or_add_pPr()
    pstyle = OxmlElement("w:pStyle")
    pstyle.set(qn("w:val"), "1")
    ppr.insert(0, pstyle)
    return doc


class EngineHardeningP0Tests(unittest.TestCase):
    """P0 致命缺陷回归测试。"""

    def test_p0_1_copy_element_preserves_charts_external_links_and_prunes_broken_chart(self):
        src = Document()
        _attach_synthetic_chart(src)
        p_link = src.add_paragraph("外链：")
        ext_rid = src.part.relate_to("https://example.org/spec", RT.HYPERLINK, is_external=True)
        hlink = parse_xml(f'<w:hyperlink {nsdecls("w", "r")} r:id="{ext_rid}"><w:r><w:t>规范</w:t></w:r></w:hyperlink>')
        p_link._p.append(hlink)

        # 构造一个源文档本身已损坏的空 <c:chart/>（缺 r:id）
        p_broken = src.add_paragraph("损坏图表旁文字")
        p_broken._p.append(parse_xml(
            f'<w:r {nsdecls("w", "wp", "a")} xmlns:c="{_C_NS}">'
            '<w:drawing><wp:inline><wp:extent cx="100" cy="100"/><wp:docPr id="9" name="Bad"/>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            '<c:chart/>'
            '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
        ))

        dst = Document()
        for el in list(src.element.body):
            if el.tag == qn("w:p"):
                dst.element.body.insert(len(dst.element.body) - 1, copy_element_with_rels(el, src, dst))

        charts = list(dst.element.body.iter(f"{{{_C_NS}}}chart"))
        self.assertEqual(len(charts), 1, "合法图表应完整保留，损坏空图表应被剪枝")
        chart_rid = charts[0].get(f"{{{_R_NS}}}id")
        self.assertIn(chart_rid, dst.part.rels)
        cloned_chart_part = dst.part.rels[chart_rid].target_part
        self.assertIn("rId1", cloned_chart_part.rels)
        self.assertEqual(cloned_chart_part.rels["rId1"].target_part.blob, b"PK\x03\x04dummy-xlsx-payload")

        # 验证外部超链接保留
        links = list(dst.element.body.iter(qn("w:hyperlink")))
        self.assertEqual(len(links), 1)
        new_ext_rid = links[0].get(qn("r:id"))
        self.assertTrue(dst.part.rels[new_ext_rid].is_external)
        self.assertEqual(dst.part.rels[new_ext_rid].target_ref, "https://example.org/spec")

        validate_relationship_closure(dst)
        assert_valid_docx_ooxml(dst, strict_order=True)

    def test_p0_2_numbering_order_and_v3_fast_prepend(self):
        src = Document()
        src.add_paragraph("源列表 1", style="List Number")
        dst = Document()
        dst.add_paragraph("目标列表 1", style="List Bullet")

        importer = PackageImporter(source=src, target=dst)
        for el in importer.import_body_contents():
            dst.element.body.insert(len(dst.element.body) - 1, el)

        tags = [etree.QName(c).localname for c in dst.part.numbering_part.element]
        last_abs = max(i for i, t in enumerate(tags) if t == "abstractNum")
        first_num = tags.index("num")
        self.assertLess(last_abs, first_num)
        assert_valid_docx_ooxml(dst, strict_order=True)

        # v3 assemble_document 含 page_sequences 时走前插快路径且保持 OOXML 合法
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            body_path = root / "body.docx"
            out_path = root / "assembled.docx"
            bdoc = Document()
            bdoc.add_paragraph("第一章 正文")
            bdoc.add_paragraph("列表项", style="List Number")
            bdoc.add_picture(io.BytesIO(_png_bytes()), width=Inches(1.0))
            bdoc.save(body_path)

            cfg = ProjectConfig({
                "schema_version": 3,
                "project_name": "FastPrependTest",
                "format": {"ref": "preset:academic-basic@1.0.0"},
                "formatting": {"mode": "preserve"},
                "layout": {
                    "page_sequences": {"main": {"format": "decimal", "start": 1}},
                    "parts": {
                        "toc": {"kind": "generated_toc"},
                        "body": {"kind": "content", "page_sequence": "main", "section_type": "nextPage"},
                    },
                },
                "output": {
                    "documents": [
                        {"id": "main", "filename": "out.docx", "parts": ["toc", "body"]}
                    ]
                },
            })
            nodes = [{"level": 1, "title": "第一章 正文", "bookmark_name": "_Toc_001", "bm_id": 1}]
            assemble_document(cfg, cfg.documents[0], body_path, nodes, {"_Toc_001": 1}, out_path)
            assert_valid_docx_ooxml(out_path, strict_order=True)

    def test_p0_3_wps_numeric_style_dedup_and_single_default(self):
        wps_doc = _make_wps_style_doc()
        dst = Document()
        remap = merge_styles_into_doc(wps_doc, dst)
        self.assertEqual(remap.get("1"), "Normal")
        self.assertEqual(remap.get("11"), "DefaultParagraphFont")

        for el in list(wps_doc.element.body):
            if el.tag == qn("w:p"):
                cloned = copy_element_with_rels(el, wps_doc, dst)
                remap_element_style_ids(cloned, remap)
                dst.element.body.insert(len(dst.element.body) - 1, cloned)

        # 验证 basedOn="1" 已同步改写为 "Normal"
        custom_s = dst.part.styles._element.find(f".//{qn('w:style')}[@{qn('w:styleId')}='CustomWps']")
        self.assertIsNotNone(custom_s)
        self.assertEqual(custom_s.find(qn("w:basedOn")).get(qn("w:val")), "Normal")
        assert_valid_docx_ooxml(dst, strict_order=True)

    def test_p0_4_docx_outline_hidden_parent_no_bookmark_collision_or_empty_anchor(self):
        with tempfile.TemporaryDirectory() as tmp:
            src_dir = Path(tmp)
            for idx in (1, 2):
                d = Document()
                d.add_paragraph(f"第{idx}章 主题")
                d.add_paragraph(f"1.第{idx}章第一项")
                d.save(src_dir / f"ch{idx}.docx")

            doc = Document()
            nodes = [
                {
                    "level": 1,
                    "title": "第1章 主题",
                    "type": "docx_outline",
                    "file": "ch1.docx",
                    "add_heading_before_content": False,
                    "bookmark_name": "_Toc_auto_001",
                    "bm_id": 1,
                    "children": [
                        {
                            "level": 2,
                            "title": "1.第1章第一项",
                            "source_text": "1.第1章第一项",
                            "bookmark_name": "_Toc_auto_002",
                            "bm_id": 2,
                        }
                    ],
                },
                {
                    "level": 1,
                    "title": "第2章 主题",
                    "type": "docx_outline",
                    "file": "ch2.docx",
                    "add_heading_before_content": False,
                    "bookmark_name": "_Toc_auto_003",
                    "bm_id": 3,
                    "children": [
                        {
                            "level": 2,
                            "title": "1.第2章第一项",
                            "source_text": "1.第2章第一项",
                            "bookmark_name": "_Toc_auto_004",
                            "bm_id": 4,
                        }
                    ],
                },
            ]
            for i, node in enumerate(nodes):
                render_tree_node_recursive(doc, node, src_dir, DEFAULT_FONTS, is_first_section=(i == 0))

            # 无重复书签 ID 且无纯空锚点段落
            bm_ids = [b.get(qn("w:id")) for b in doc.element.body.iter(qn("w:bookmarkStart"))]
            self.assertEqual(len(bm_ids), len(set(bm_ids)), f"发现重复书签 ID: {bm_ids}")
            empty_pbb = [
                p for p in doc.paragraphs
                if not p.text.strip() and p._p.find(f".//{qn('w:pageBreakBefore')}") is not None
            ]
            self.assertEqual(empty_pbb, [], "隐藏父标题不应插入纯空分页占位段落")
            assert_valid_docx_ooxml(doc, strict_order=True)

    def test_p0_5_toc_xml_escaping_and_right_corridor(self):
        fmt = resolve_format_package(
            "preset:academic-basic@1.0.0",
            overrides={"toc": {"right_indent_mm": 19.0}},
        )
        doc = Document()
        title = '深化改革 推进<示范教材> & "标准"（第一名）'
        p = add_styled_toc_entry(doc, title, page_num=266, level=2, resolved_format=fmt, bookmark_name="_Toc_001")
        full_text = "".join(t.text or "" for t in p._p.iter(qn("w:t")))
        self.assertIn(title, full_text)
        ppr = p._p.find(qn("w:pPr"))
        self.assertIsNotNone(ppr.find(qn("w:ind")).get(qn("w:right")))
        self.assertEqual(ppr.find(qn("w:overflowPunct")).get(qn("w:val")), "0")
        assert_valid_docx_ooxml(doc, strict_order=True)

    def test_p0_6_zero_byte_docx_error_message_diagnostics_and_explicit_tree_skip(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp)
            empty_path = src / "11_empty_placeholder.docx"
            empty_path.write_bytes(b"")
            valid_path = src / "01_valid.docx"
            d = Document()
            d.add_paragraph("有效内容")
            d.save(valid_path)

            with self.assertRaises(ConfigError) as ctx:
                inspect_docx(empty_path)
            self.assertIn("11_empty_placeholder.docx", str(ctx.exception))

            findings = analyze_docx_file(empty_path)
            self.assertEqual(len(findings), 1)
            self.assertEqual(findings[0].category, "empty_docx_file")

            cfg = ProjectConfig({
                "schema_version": 2,
                "project_name": "SkipZeroByte",
                "source": {
                    "strategy": "explicit_tree",
                    "tree": [{"level": 1, "title": "一、有效章", "type": "docx", "file": "01_valid.docx"}],
                },
            })
            prepared = prepare_project_build(src, cfg)
            self.assertEqual(len(prepared.inspections), 1)

    def test_p0_7_ooxml_preflight_blocks_corrupt_docx_before_word_invocation(self):
        with tempfile.TemporaryDirectory() as tmp:
            bad_path = Path(tmp) / "broken_chart.docx"
            d = Document()
            p = d.add_paragraph()
            p._p.append(parse_xml(
                f'<w:r {nsdecls("w", "wp", "a")} xmlns:c="{_C_NS}">'
                '<w:drawing><wp:inline><wp:extent cx="100" cy="100"/><wp:docPr id="1" name="Bad"/>'
                '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                '<c:chart/>'
                '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
            ))
            d.save(bad_path)

            errors = validate_docx_ooxml(bad_path)
            self.assertTrue(any("c:chart" in e for e in errors))

            backend = MacAppleScriptBackend()
            with patch.object(
                MacAppleScriptBackend,
                "static_status",
                return_value=BackendStatus(True, "ok", "exact"),
            ), patch("lib.office.mac_applescript.subprocess.run") as mock_run:
                with self.assertRaises(OfficeBackendError) as ctx:
                    backend.inspect_bookmarks(bad_path, Path(tmp) / "out.pdf", [])
                self.assertIn("已拦截损坏的 DOCX", str(ctx.exception))
                mock_run.assert_not_called()


class EngineHardeningP1AndCapabilitiesTests(unittest.TestCase):
    """P1 缺陷修复与高频实用排版能力测试。"""

    def test_p1_keepnext_order_docpr_dedup_pagebreak_retention_and_table_guards(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            for idx in (1, 2):
                s = Document()
                h = s.add_paragraph("一、核心标题")
                # 故意把 w:rPr 放进 pPr，测试追加 keepNext 后仍符合 ECMA-376 顺序
                h._p.get_or_add_pPr().append(OxmlElement("w:rPr"))
                s.add_picture(io.BytesIO(_png_bytes(color=(10 * idx, 80, 120))), width=Inches(1.0))
                # 空段落仅含显式分页符
                p_br = s.add_paragraph()
                r_br = p_br.add_run()
                br = OxmlElement("w:br")
                br.set(qn("w:type"), "page")
                r_br._r.append(br)
                # 数据表格（验证 cantSplit 与 tblHeader）
                tbl = s.add_table(rows=2, cols=2)
                tbl.cell(0, 0).text = "序号"
                tbl.cell(0, 1).text = "名称"
                tbl.cell(1, 0).text = "1"
                tbl.cell(1, 1).text = f"项目 {idx}"
                s.save(root / f"s{idx}.docx")

            dst = Document()
            render_docx_file(dst, root / "s1.docx")
            render_docx_file(dst, root / "s2.docx")

            # 1. docPr/@id 全局唯一
            dp_ids = [dp.get("id") for dp in dst.element.body.iter(qn("wp:docPr"))]
            self.assertEqual(len(dp_ids), 2)
            self.assertEqual(len(set(dp_ids)), 2)

            # 2. 空段落分页符保留
            page_brs = [
                br for br in dst.element.body.iter(qn("w:br"))
                if br.get(qn("w:type")) == "page"
            ]
            self.assertGreaterEqual(len(page_brs), 2)

            # 3. 表格跨页防护 cantSplit + tblHeader
            tables = dst.element.body.findall(qn("w:tbl"))
            self.assertEqual(len(tables), 2)
            for tbl in tables:
                rows = tbl.findall(qn("w:tr"))
                self.assertIsNotNone(rows[0].find(f"./{qn('w:trPr')}/{qn('w:tblHeader')}"))
                for tr in rows:
                    self.assertIsNotNone(tr.find(f"./{qn('w:trPr')}/{qn('w:cantSplit')}"))

            # 4. 全量严格 OOXML 顺序校验（验证 keepNext 排在 rPr 之前）
            assert_valid_docx_ooxml(dst, strict_order=True)

    def test_p1_4_apply_roles_skips_body_indent_on_pure_image_paragraph(self):
        fmt = resolve_format_package("preset:academic-basic@1.0.0")
        doc = Document()
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.add_run().add_picture(io.BytesIO(_png_bytes()), width=Inches(1.5))
        p_txt = doc.add_paragraph("正文文字段落")

        report = apply_roles(doc, {"0": "body", "1": "body"}, fmt)
        self.assertEqual(report.styled_paragraphs_count, 1)
        self.assertIsNone(p_img._p.find(f".//{qn('w:pStyle')}"))
        self.assertEqual(p_img.alignment, WD_ALIGN_PARAGRAPH.CENTER)
        self.assertEqual(p_txt._p.find(f".//{qn('w:pStyle')}").get(qn("w:val")), "SynthBody")

    def test_p1_5_em_dash_footer_recognized_by_qa_and_label_extractor(self):
        import contextlib
        with tempfile.TemporaryDirectory() as tmp:
            pdf_path = Path(tmp) / "em_dash.pdf"
            with pymupdf.open() as pdf:
                # 使用 PyMuPDF 内置中文字体 china-ss 真正写入全角破折号 — (U+2014)
                p1 = pdf.new_page(width=595, height=842)
                p1.insert_text((480, 810), "— 1 —", fontsize=12, fontname="china-ss")
                p2 = pdf.new_page(width=595, height=842)
                p2.insert_text((72, 120), "Line one content\nLine two content\nLine three content", fontsize=12)
                p2.insert_text((72, 810), "— 12 —", fontsize=12, fontname="china-ss")
                pdf.save(str(pdf_path))

            labels = extract_pdf_page_labels(pdf_path)
            self.assertEqual(labels, {1: "1", 2: "12"})
            stdout_buf = io.StringIO()
            with contextlib.redirect_stdout(stdout_buf):
                passed = run_qa_assertions(str(pdf_path), ignore_front_pages=0)
            self.assertFalse(passed)
            self.assertIn("发现空白页: 第 [1] 页", stdout_buf.getvalue())

    def test_p1_7_cm_length_unit_and_schema(self):
        lv = LengthValue(1.5, "cm")
        self.assertEqual(lv.to_twip(), LengthValue(15.0, "mm").to_twip())
        self.assertAlmostEqual(lv.to_pt(), LengthValue(15.0, "mm").to_pt(), places=4)
        fmt = resolve_format_package(
            "preset:academic-basic@1.0.0",
            overrides={
                "styles": {
                    "toc_2": {
                        "paragraph": {
                            "left_indent": {"value": 0.74, "unit": "cm"},
                        }
                    }
                }
            },
        )
        self.assertEqual(fmt.styles["toc_2"].paragraph.left_indent.unit, "cm")

    def test_mirror_em_dash_footer_and_multiline_toc_super_title(self):
        fmt = resolve_format_package(
            "preset:academic-basic@1.0.0",
            overrides={
                "toc": {
                    "super_title": ["示例省中等职业学校教师", "任职资格申报印证材料"],
                    "title": "目  录",
                    "right_indent_mm": 19.0,
                },
                "footer": {
                    "mode": "managed",
                    "format": "em_dash_number",
                    "alignment": "mirror",
                },
            },
        )
        cfg = ProjectConfig({
            "schema_version": 3,
            "project_name": "MirrorFooterTest",
            "format": {
                "ref": "preset:academic-basic@1.0.0",
                "overrides": {
                    "toc": {
                        "super_title": ["示例省中等职业学校教师", "任职资格申报印证材料"],
                        "right_indent_mm": 19.0,
                    },
                    "footer": {"mode": "managed", "format": "em_dash_number", "alignment": "mirror"},
                },
            },
            "formatting": {"mode": "restyle"},
        })
        doc = Document()
        append_toc(doc, cfg, {"toc": {"links": "internal"}}, [{"level": 1, "title": "一、材料", "bookmark_name": "_Toc_1"}], {"_Toc_1": 1})
        texts = [p.text for p in doc.paragraphs]
        self.assertEqual(texts[0], "示例省中等职业学校教师")
        self.assertEqual(texts[1], "任职资格申报印证材料")
        self.assertEqual(texts[2], "目  录")

        body_doc = Document()
        body_doc.add_paragraph("正文")
        normalize_body_sections(body_doc, cfg)
        self.assertTrue(body_doc.settings.odd_and_even_pages_header_footer)
        odd_p = body_doc.sections[0].footer.paragraphs[0]
        even_p = body_doc.sections[0].even_page_footer.paragraphs[0]
        self.assertEqual(odd_p._p.find(f".//{qn('w:jc')}").get(qn("w:val")), "right")
        self.assertEqual(even_p._p.find(f".//{qn('w:jc')}").get(qn("w:val")), "left")
        self.assertIn("—", "".join(t.text or "" for t in odd_p._p.iter(qn("w:t"))))
        assert_valid_docx_ooxml(body_doc, strict_order=True)

    def test_dirty_source_helpers_and_ccw90_landscape_rotation(self):
        # 1. strip_leading_mini_toc 剥离前置手工目录
        d = Document()
        d.add_paragraph("目  录")
        d.add_paragraph("一、测试项\t1")
        d.add_paragraph("一、真实正文标题")
        d.add_paragraph("正文段落")
        elems = [el for el in d.element.body if el.tag == qn("w:p")]
        stripped = strip_leading_mini_toc(elems)
        self.assertEqual(len(stripped), 2)
        self.assertIn("真实正文标题", "".join(stripped[0].itertext()))

        # 2. split_mixed_drawing_text_paragraph 拆分图文粘连
        d2 = Document()
        p_mix = d2.add_paragraph()
        p_mix.add_run().add_picture(io.BytesIO(_png_bytes()), width=Inches(1.0))
        p_mix.add_run("2.下一条标题")
        parts = split_mixed_drawing_text_paragraph(p_mix._p)
        self.assertEqual(len(parts), 2)
        self.assertIsNotNone(parts[0].find(f".//{qn('w:drawing')}"))
        self.assertEqual("".join(t.text or "" for t in parts[1].iter(qn("w:t"))), "2.下一条标题")

        # 3. 横向证书逆时针 90° 旋转（宽 800 x 高 500 -> 宽 500 x 高 800）
        with tempfile.TemporaryDirectory() as tmp:
            img_path = Path(tmp) / "cert.png"
            img_path.write_bytes(_png_bytes(size=(800, 500)))
            out_bytes, (fw, fh) = load_normalized_image_for_insertion(img_path, landscape_rotation="ccw90")
            self.assertIsNotNone(out_bytes)
            self.assertEqual((fw, fh), (500, 800))

            # 嵌入 DOCX 内的横向图也支持 normalize_embedded_docx_images
            d3 = Document()
            d3.add_picture(str(img_path), width=Inches(5.0))
            changed = normalize_embedded_docx_images(d3, landscape_rotation="ccw90")
            self.assertEqual(changed, 1)
            blip = next(d3.element.body.iter(qn("a:blip")))
            rid = blip.get(qn("r:embed"))
            with Image.open(io.BytesIO(d3.part.rels[rid].target_part.blob)) as rotated_im:
                self.assertEqual(rotated_im.size, (500, 800))

    def test_docx_outline_style_and_outline_level_filtering_plus_year_guard(self):
        # 年份前缀保护：2025.01—2027.12 不误判为序号；1.2025.01 正确识别序号 1
        self.assertIsNone(_match_heading_numbering("2025.01—2027.12担任兼职教师"))
        self.assertEqual(_match_heading_numbering("1.2025.01—2027.12担任兼职教师")[:2], ("digit_dot", 1))

        with tempfile.TemporaryDirectory() as tmp:
            src_dir = Path(tmp)
            d = Document()
            d.add_heading("（一）国家级", level=2)
            d.add_paragraph("普通正文不应命中")
            d.add_heading("1.示例获奖项目", level=3)
            d.save(src_dir / "ch.docx")

            d_empty = Document()
            d_empty.add_paragraph("仅纯正文无子标题")
            d_empty.save(src_dir / "flat.docx")

            cfg = ProjectConfig({
                "schema_version": 2,
                "project_name": "OutlineStyleFilter",
                "source": {
                    "strategy": "explicit_tree",
                    "tree": [
                        {
                            "level": 1,
                            "title": "一、按大纲级别提取",
                            "type": "docx_outline",
                            "file": "ch.docx",
                            "outline_rules": [
                                {"outline_levels": [2], "level": 2},
                                {"styles": ["Heading 3"], "level": 3},
                            ],
                        },
                        {
                            "level": 1,
                            "title": "二、允许零子标题",
                            "type": "docx_outline",
                            "file": "flat.docx",
                            "allow_empty": True,
                            "outline_rules": [{"styles": ["Heading 2"], "level": 2}],
                        },
                    ],
                },
            })
            tree = build_outline(src_dir, cfg)
            self.assertEqual([c["title"] for c in tree[0]["children"]], ["（一）国家级", "1.示例获奖项目"])
            self.assertEqual(tree[1]["children"], [])

    @unittest.skipUnless(os.environ.get("DOCUMENT_SYNTHESIS_WORD_TEST") == "1", "opt-in local Word test")
    def test_real_word_opens_and_paginates_hardened_package(self):
        """真实本机 Microsoft Word 端到端验证：WPS 样式 + 原生图表 + 镜像破折号页脚 + 多行特殊字符目录 + 跨页表格。"""
        with tempfile.TemporaryDirectory(prefix="hardening-word-", dir=os.environ.get("DOCUMENT_SYNTHESIS_TEST_DIR")) as tmp:
            root = Path(tmp)
            src_wps = root / "wps_chart_src.docx"
            s = _make_wps_style_doc()
            s.add_paragraph("一、含图表与表格章节")
            _attach_synthetic_chart(s, include_external_xlsx=False)
            tbl = s.add_table(rows=3, cols=2)
            tbl.cell(0, 0).text = "编号"
            tbl.cell(0, 1).text = "说明"
            tbl.cell(1, 0).text = "1"
            tbl.cell(1, 1).text = "示例条目一"
            tbl.cell(2, 0).text = "2"
            tbl.cell(2, 1).text = "示例条目二"
            s.save(src_wps)

            body_path = root / "body.docx"
            bdoc = Document()
            node = {
                "level": 1,
                "title": "一、含<图表> & WPS样式章节",
                "type": "docx",
                "file": "wps_chart_src.docx",
                "bookmark_name": "_Toc_hard_001",
                "bm_id": 1,
            }
            render_tree_node_recursive(bdoc, node, root, DEFAULT_FONTS, is_first_section=True)
            bdoc.save(body_path)

            cfg = ProjectConfig({
                "schema_version": 3,
                "project_name": "HardeningWordE2E",
                "format": {
                    "ref": "preset:academic-basic@1.0.0",
                    "overrides": {
                        "toc": {
                            "super_title": ["示例合成材料汇编", "端到端测试卷"],
                            "right_indent_mm": 19.0,
                        },
                        "footer": {"mode": "managed", "format": "em_dash_number", "alignment": "mirror"},
                    },
                },
                "formatting": {"mode": "restyle"},
                "layout": {
                    "page_sequences": {"main": {"format": "decimal", "start": 1}},
                    "parts": {
                        "toc": {"kind": "generated_toc"},
                        "body": {"kind": "content", "page_sequence": "main", "section_type": "nextPage"},
                    },
                },
                "output": {
                    "documents": [
                        {"id": "main", "filename": "hardened.docx", "parts": ["toc", "body"]}
                    ]
                },
            })
            out_docx = root / "hardened.docx"
            out_pdf = root / "hardened.pdf"
            assemble_document(cfg, cfg.documents[0], body_path, [node], {"_Toc_hard_001": 1}, out_docx)
            assert_valid_docx_ooxml(out_docx, strict_order=True)

            page_map = inspect_document(out_docx, out_pdf, ["_Synth_toc", "_Synth_body", "_Toc_hard_001"])
            self.assertEqual(page_map["_Synth_toc"]["physical_page"], 1)
            self.assertEqual(page_map["_Synth_body"]["printed_page"], 1)
            self.assertEqual(page_map["_Toc_hard_001"]["printed_page"], 1)
            self.assertTrue(out_pdf.is_file())
            labels = extract_pdf_page_labels(out_pdf)
            self.assertEqual(labels.get(page_map["_Synth_body"]["physical_page"]), "1")


if __name__ == "__main__":
    unittest.main()
