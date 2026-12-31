# -*- coding: utf-8 -*-
"""原生 Word 可更新目录（--updatable-toc / toc.updatable）单元测试。"""

from __future__ import annotations

import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

from lib.config import ConfigError, _normalize_documents
from lib.delivery import validate_delivery_structure
from lib.field_updater import build_field_index
from lib.ooxml_validator import assert_valid_docx_ooxml
from lib.pagination import OfficeExportError
from lib.updatable_toc import (
    UPDATABLE_TOC_ENV,
    convert_docx_to_updatable_toc,
    extract_native_toc_entries,
    has_native_toc_field,
    is_updatable_toc_enabled,
)
from lib.workbench import _scoped_build_env


def _build_static_toc_sample(path: Path) -> None:
    """构造带 _Synth_part_toc/_Synth_entry_/_Synth_body 的最小静态目录 DOCX。"""
    doc = Document()
    body = doc.element.body
    # 清空默认空段落
    for child in list(body):
        if child.tag == qn("w:p"):
            body.remove(child)

    def append_xml(xml_str: str) -> None:
        sect = body.find(qn("w:sectPr"))
        el = parse_xml(xml_str)
        if sect is not None:
            sect.addprevious(el)
        else:
            body.append(el)

    # 目录标题
    append_xml(
        f'<w:p {nsdecls("w")}>'
        '<w:bookmarkStart w:id="1" w:name="_Synth_toc"/>'
        '<w:r><w:t>目  录</w:t></w:r>'
        '<w:bookmarkEnd w:id="1"/>'
        '</w:p>'
    )
    # 静态目录条目 0 (L1 bold)
    append_xml(
        f'<w:p {nsdecls("w")}>'
        '<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8958"/></w:tabs>'
        '<w:spacing w:before="80" w:after="40" w:line="420" w:lineRule="exact"/>'
        '<w:ind w:left="0" w:right="1080"/><w:jc w:val="left"/></w:pPr>'
        '<w:bookmarkStart w:id="2" w:name="_Synth_entry_00000"/>'
        '<w:hyperlink w:anchor="_Toc_auto_001" w:history="1">'
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
        '<w:b/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>'
        '<w:t>一、测试章节</w:t></w:r>'
        '<w:r><w:tab/><w:t>1</w:t></w:r>'
        '</w:hyperlink>'
        '<w:bookmarkEnd w:id="2"/>'
        '</w:p>'
    )
    # 静态目录条目 1 (L2 non-bold) + _Synth_part_toc_end
    append_xml(
        f'<w:p {nsdecls("w")}>'
        '<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8958"/></w:tabs>'
        '<w:spacing w:before="10" w:after="10" w:line="340" w:lineRule="exact"/>'
        '<w:ind w:left="420" w:right="1080"/><w:jc w:val="left"/></w:pPr>'
        '<w:bookmarkStart w:id="3" w:name="_Synth_entry_00001"/>'
        '<w:bookmarkStart w:id="4" w:name="_Synth_part_toc_end"/>'
        '<w:hyperlink w:anchor="_Toc_auto_002" w:history="1">'
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
        '<w:b w:val="0"/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>'
        '<w:t>1.子条目示例</w:t></w:r>'
        '<w:r><w:tab/><w:t>2</w:t></w:r>'
        '</w:hyperlink>'
        '<w:bookmarkEnd w:id="4"/>'
        '<w:bookmarkEnd w:id="3"/>'
        '</w:p>'
    )
    # 正文 L1 标题
    append_xml(
        f'<w:p {nsdecls("w")}>'
        '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>'
        '<w:bookmarkStart w:id="5" w:name="_Synth_body"/>'
        '<w:bookmarkStart w:id="6" w:name="_Toc_auto_001"/>'
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="黑体"/>'
        '<w:b/><w:color w:val="000000"/><w:sz w:val="32"/></w:rPr><w:t>一、测试章节</w:t></w:r>'
        '<w:bookmarkEnd w:id="6"/>'
        '<w:bookmarkEnd w:id="5"/>'
        '</w:p>'
    )
    # 正文 L2 标题
    append_xml(
        f'<w:p {nsdecls("w")}>'
        '<w:pPr><w:outlineLvl w:val="1"/></w:pPr>'
        '<w:bookmarkStart w:id="7" w:name="_Toc_auto_002"/>'
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="黑体"/>'
        '<w:b/><w:color w:val="000000"/><w:sz w:val="28"/></w:rPr><w:t>1.子条目示例</w:t></w:r>'
        '<w:bookmarkEnd w:id="7"/>'
        '</w:p>'
    )
    doc.save(str(path))


class UpdatableTocTests(unittest.TestCase):
    def test_is_updatable_toc_enabled_precedence(self):
        with _scoped_build_env(use_font_fallbacks=False, allow_draft=False, updatable_toc=False):
            self.assertFalse(is_updatable_toc_enabled({"toc": {}}))
            self.assertTrue(is_updatable_toc_enabled({"toc": {"updatable": True}}))
            self.assertFalse(is_updatable_toc_enabled({"toc": {"updatable": True}}, draft=True))
            self.assertFalse(is_updatable_toc_enabled({"toc": {"updatable": True}}, has_content=False))

        with _scoped_build_env(use_font_fallbacks=False, allow_draft=False, updatable_toc=True):
            self.assertEqual(os.environ.get(UPDATABLE_TOC_ENV), "1")
            self.assertTrue(is_updatable_toc_enabled({"toc": {}}))
            self.assertFalse(is_updatable_toc_enabled({"toc": {"updatable": False}}))
            self.assertFalse(is_updatable_toc_enabled({"toc": {}}, has_content=False))
            self.assertFalse(is_updatable_toc_enabled({"toc": {}}, draft=True))

    def test_config_validation_for_toc_updatable(self):
        docs = _normalize_documents(
            {
                "schema_version": 2,
                "project_name": "demo",
                "output": {
                    "documents": [
                        {
                            "id": "main",
                            "filename": "main.docx",
                            "parts": ["toc", "body"],
                            "toc": {"reference": "main", "links": "internal", "updatable": True},
                        }
                    ]
                },
            }
        )
        self.assertTrue(docs[0]["toc"]["updatable"])

        with self.assertRaises(ConfigError):
            _normalize_documents(
                {
                    "schema_version": 2,
                    "project_name": "demo",
                    "output": {
                        "documents": [
                            {
                                "id": "main",
                                "filename": "main.docx",
                                "parts": ["toc", "body"],
                                "toc": {"reference": "main", "links": "internal", "updatable": "yes"},
                            }
                        ]
                    },
                }
            )

        with self.assertRaises(ConfigError):
            _normalize_documents(
                {
                    "schema_version": 2,
                    "project_name": "demo",
                    "output": {
                        "documents": [
                            {"id": "body_doc", "filename": "body.docx", "parts": ["body"]},
                            {
                                "id": "toc_only",
                                "filename": "toc.docx",
                                "parts": ["toc"],
                                "toc": {"reference": "body_doc", "links": "none", "updatable": True},
                            },
                        ]
                    },
                }
            )

    def test_convert_static_docx_to_updatable_toc_without_dirty_flag(self):
        with tempfile.TemporaryDirectory() as tmp:
            docx_path = Path(tmp) / "sample.docx"
            _build_static_toc_sample(docx_path)

            info = convert_docx_to_updatable_toc(docx_path, links_mode="internal")
            self.assertTrue(info["converted"])
            self.assertEqual(info["entry_count"], 2)
            self.assertEqual(info["toc_levels"], 2)
            self.assertEqual(info["heading_styles"], 2)

            assert_valid_docx_ooxml(docx_path, strict_order=True)

            with zipfile.ZipFile(docx_path) as zf:
                doc_xml = zf.read("word/document.xml").decode("utf-8")
                styles_xml = zf.read("word/styles.xml").decode("utf-8")

            self.assertNotIn('dirty="true"', doc_xml)
            self.assertIn("Table of Contents", doc_xml)
            self.assertIn("_Synth_toc", doc_xml)
            self.assertIn("_Synth_part_toc_end", doc_xml)
            self.assertIn('w:styleId="TOC1"', styles_xml)
            self.assertIn('w:styleId="TOC2"', styles_xml)
            self.assertIn('w:styleId="SynthAutoTocH1"', styles_xml)
            self.assertIn('w:styleId="SynthAutoTocH2"', styles_xml)

            doc = Document(str(docx_path))
            self.assertTrue(has_native_toc_field(doc))

    def test_extract_native_toc_entries_and_validate_delivery_structure(self):
        with tempfile.TemporaryDirectory() as tmp:
            docx_path = Path(tmp) / "refreshed.docx"
            _build_static_toc_sample(docx_path)
            convert_docx_to_updatable_toc(docx_path, links_mode="internal")

            # 模拟 Word 刷新目录后写回的缓存条目（包含嵌套 PAGEREF _Toc 域）
            doc = Document(str(docx_path))
            sdt_content = doc.element.body.find(f".//{qn('w:sdtContent')}")
            for child in list(sdt_content):
                sdt_content.remove(child)
            sdt_content.append(parse_xml(
                f'<w:p {nsdecls("w")}>'
                '<w:pPr><w:pStyle w:val="TOC1"/></w:pPr>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> TOC \\h \\z \\t "Synth Auto TOC Heading 1,1,Synth Auto TOC Heading 2,2" </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                '<w:hyperlink w:anchor="_Toc_auto_001" w:history="1">'
                '<w:r><w:t>一、测试章节</w:t></w:r>'
                '<w:r><w:tab/></w:r>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> PAGEREF _Toc_auto_001 \\h </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                '<w:r><w:t>1</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '</w:hyperlink></w:p>'
            ))
            sdt_content.append(parse_xml(
                f'<w:p {nsdecls("w")}>'
                '<w:pPr><w:pStyle w:val="TOC2"/></w:pPr>'
                '<w:hyperlink w:anchor="_Toc_auto_002" w:history="1">'
                '<w:r><w:t>1.子条目示例</w:t></w:r>'
                '<w:r><w:tab/></w:r>'
                '<w:r><w:t>2</w:t></w:r>'
                '</w:hyperlink></w:p>'
            ))
            sdt_content.append(parse_xml(
                f'<w:p {nsdecls("w")}>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '</w:p>'
            ))
            doc.save(str(docx_path))

            # build_field_index 应忽略 TOC SDT 内部的 Word 自动 PAGEREF _Toc 域
            self.assertEqual(build_field_index(docx_path).pageref_targets, ())

            entries = extract_native_toc_entries(Document(str(docx_path)))
            self.assertEqual(entries, [("一、测试章节", "1"), ("1.子条目示例", "2")])

            spec = {"id": "main", "parts": ["toc", "body"], "toc": {"reference": "main", "links": "internal", "updatable": True}}
            nodes = [
                {"title": "一、测试章节", "level": 1, "bookmark_name": "_Toc_auto_001"},
                {"title": "1.子条目示例", "level": 2, "bookmark_name": "_Toc_auto_002"},
            ]
            ref_map = {
                "_Toc_auto_001": {"printed_page": 1, "expected_label": "1"},
                "_Toc_auto_002": {"printed_page": 2, "expected_label": "2"},
            }
            validate_delivery_structure(docx_path, spec, nodes, reference_map=ref_map)

            # 页码不匹配时应报错
            bad_ref = {
                "_Toc_auto_001": {"printed_page": 1, "expected_label": "1"},
                "_Toc_auto_002": {"printed_page": 9, "expected_label": "9"},
            }
            with self.assertRaises(OfficeExportError):
                validate_delivery_structure(docx_path, spec, nodes, reference_map=bad_ref)

    def test_cli_and_ui_expose_updatable_toc_option(self):
        repo_root = Path(__file__).resolve().parents[1]
        env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
        for script in ("synthesize.py", "smoke_test.py"):
            res = subprocess.run(
                [sys.executable, str(repo_root / script), "--help"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=env,
                check=True,
            )
            self.assertIn("--updatable-toc", res.stdout)

        html = (repo_root / "lib" / "ui_assets" / "index.html").read_text(encoding="utf-8")
        self.assertIn('id="opt-updatable-toc"', html)
        self.assertIn("updatable_toc", html)


if __name__ == "__main__":
    unittest.main()
