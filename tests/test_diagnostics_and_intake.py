"""Tests for mirrorMargins stripping, EXIF image normalization, source diagnostics, and intake."""

import hashlib
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
import zipfile

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
import numpy as np
from PIL import Image
import pymupdf

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from lib.composition import assemble_document
from lib.config import ProjectConfig
from lib.content_integrity import build_expected_inventory, verify_content_integrity
from lib.engine import UnifiedSynthesizer
from lib.intake import (
    apply_intake_plan,
    inspect_staging_directory,
    merge_images_to_pdf,
    parse_filename_instruction,
)
from lib.renderers import render_image_file
from lib.source_diagnostics import analyze_docx_file


class GeneralizationAndToolingTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name).resolve()

    def test_static_template_auto_strips_mirror_margins_when_restarting_section(self):
        cover = self.root / "cover.docx"
        cdoc = Document()
        cdoc.add_paragraph("封面标题")
        cdoc.settings.element.append(OxmlElement("w:mirrorMargins"))
        cdoc.save(cover)

        preface = self.root / "preface.docx"
        pdoc = Document()
        pdoc.add_paragraph("序言正文第一段。")
        pdoc.save(preface)

        cfg = ProjectConfig(
            {
                "schema_version": 2,
                "project_name": "mirror_test",
                "cover": {"mode": "static_template", "template": str(cover)},
                "layout": {
                    "page_sequences": {"main": {"format": "decimal", "start": 1}},
                    "parts": {
                        "cover": {"kind": "cover"},
                        "preface": {"kind": "content", "source_file": str(preface), "page_sequence": "main"},
                    },
                },
                "output": {"documents": [{"id": "main", "filename": "out.docx", "parts": ["cover", "preface"]}]},
            },
            project_dir=self.root,
        )

        out = self.root / "assembled.docx"
        assemble_document(cfg, cfg.documents[0], None, [], {}, out, draft=True)

        # 原封面模板保持只读未改，成品已剥离冲突的 mirrorMargins
        self.assertIsNotNone(Document(str(cover)).settings.element.find(qn("w:mirrorMargins")))
        self.assertIsNone(Document(str(out)).settings.element.find(qn("w:mirrorMargins")))

    def test_exif_rotated_image_is_auto_transposed_and_passes_integrity_whitelist(self):
        src_dir = self.root / "proj"
        src_dir.mkdir()
        img_path = src_dir / "rotated.jpg"

        # 物理 400x200 横图，EXIF orientation=8 (顺转后应为 200x400 竖图)
        raw = Image.new("RGB", (400, 200), (240, 240, 240))
        exif = raw.getexif()
        exif[274] = 8
        raw.save(img_path, format="JPEG", exif=exif.tobytes())

        manifest = src_dir / "manifest.json"
        manifest.write_text(
            json.dumps(
                {
                    "schema_version": 2,
                    "project_name": "exif_proj",
                    "source": {
                        "strategy": "explicit_tree",
                        "tree": [{"level": 1, "title": "一、图片证明", "type": "image", "file": "rotated.jpg"}],
                    },
                    "output": {"documents": [{"id": "main", "filename": "out.docx", "parts": ["body"]}]},
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

        prepared = UnifiedSynthesizer.prepare_build(src_dir, manifest_path=manifest)
        body_doc = Document()
        p = body_doc.add_paragraph("一、图片证明")
        bm_start = OxmlElement("w:bookmarkStart")
        bm_start.set(qn("w:id"), "1")
        bm_start.set(qn("w:name"), "_Toc_auto_001")
        bm_end = OxmlElement("w:bookmarkEnd")
        bm_end.set(qn("w:id"), "1")
        p._p.append(bm_start)
        p._p.append(bm_end)
        render_image_file(body_doc, img_path)

        body_docx = self.root / "body.docx"
        body_doc.save(body_docx)
        out_docx = self.root / "out.docx"
        assemble_document(prepared.config, prepared.config.documents[0], body_docx, list(prepared.nodes), {}, out_docx, draft=True)

        # 验证嵌入 DOCX 的图片实际像素已转正为 200x400
        with zipfile.ZipFile(out_docx) as zf:
            media_names = [n for n in zf.namelist() if n.startswith("word/media/")]
            self.assertEqual(len(media_names), 1)
            embedded_size = Image.open(io.BytesIO(zf.read(media_names[0]))).size
            self.assertEqual(embedded_size, (200, 400))

        # 验证完整性白名单自动认可转正后的图片字节
        expected = build_expected_inventory(prepared, spec=prepared.config.documents[0])
        verify_content_integrity(expected, out_docx)

    def test_source_diagnostics_detects_issues_without_modifying_source(self):
        doc_path = self.root / "dirty.docx"
        doc = Document()
        doc.settings.element.append(OxmlElement("w:mirrorMargins"))
        doc.add_paragraph("d")
        doc.add_paragraph("一、第一部分")
        doc.add_paragraph("正文一。")
        doc.add_paragraph("二、第二部分")
        doc.add_paragraph("正文二。")
        # 模拟 Word numPr 自动编号充当第三部分（加粗小标题，无手写“三、”前缀）
        p_auto = doc.add_paragraph()
        p_auto.add_run("自动编号的第三部分").bold = True
        p_auto._p.get_or_add_pPr().append(
            parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
        )
        # 跳过四直接到六 -> 报告跳号
        doc.add_paragraph("六、第六部分")
        doc.add_paragraph("表1 情况统计表")
        doc.add_table(rows=1, cols=1)
        doc.add_paragraph("测试单位")
        doc.add_paragraph("2026年12月")
        orphan_bm = OxmlElement("w:bookmarkStart")
        orphan_bm.set(qn("w:id"), "99")
        orphan_bm.set(qn("w:name"), "_Hlk_orphan")
        doc.paragraphs[1]._p.append(orphan_bm)
        doc.save(doc_path)

        before_sha = hashlib.sha256(doc_path.read_bytes()).hexdigest()
        findings = analyze_docx_file(doc_path)
        after_sha = hashlib.sha256(doc_path.read_bytes()).hexdigest()
        self.assertEqual(before_sha, after_sha, "只读诊断不得修改源 DOCX 文件")

        categories = {item.category for item in findings}
        self.assertIn("mirror_margins_setting", categories)
        self.assertIn("orphan_bookmarks", categories)
        self.assertIn("typo_or_stray_text", categories)
        self.assertIn("mixed_auto_and_manual_numbering", categories)
        self.assertIn("numbering_gap", categories)
        self.assertIn("keep_next_missing", categories)
        self.assertIn("signature_keep_next_missing", categories)

    def test_intake_workflow_handles_zip_instructions_exif_blank_and_pdf_merge(self):
        raw_dir = self.root / "raw"
        target_dir = self.root / "target"
        archive_dir = self.root / "archived"
        (target_dir / "09_教师奖项").mkdir(parents=True)
        raw_dir.mkdir(parents=True)

        old_cert = target_dir / "09_教师奖项" / "1_张三二等奖.png"
        Image.new("RGB", (100, 80), (200, 200, 200)).save(old_cert)

        new_cert = raw_dir / "第9点补充，替换掉张三二等奖的印证材料.jpg"
        Image.new("RGB", (120, 90), (220, 180, 180)).save(new_cert)

        # 生成一个未标 UTF-8 位、用 GB18030 编码中文路径的真实 ZIP
        from lib.intake import decode_zip_member_name

        gb_name = "教材目录/封面.txt"
        gb_bytes = gb_name.encode("gb18030")
        placeholder = "A" * len(gb_bytes)
        zpath = raw_dir / "4.补充材料.zip"
        with zipfile.ZipFile(zpath, "w") as zf:
            zf.writestr(placeholder, b"hello")
        raw_zip = zpath.read_bytes().replace(placeholder.encode("ascii"), gb_bytes)
        zpath.write_bytes(raw_zip)

        with zipfile.ZipFile(zpath, "r") as zf:
            self.assertEqual(decode_zip_member_name(zf.infolist()[0]), gb_name)

        inst = parse_filename_instruction(new_cert.name)
        self.assertEqual(inst["action"], "replace")
        self.assertEqual(inst["target_section"], 9)

        # 只读扫描不改动文件
        report = inspect_staging_directory(raw_dir, target_dir=target_dir)
        self.assertEqual(len(report["archives"]), 1)
        replace_inst = next(item for item in report["instructions"] if item["action"] == "replace")
        self.assertEqual(replace_inst["candidate_targets"], ["09_教师奖项/1_张三二等奖.png"])
        self.assertTrue(old_cert.is_file())

        # --apply 执行解包、高置信替换与归档
        res = apply_intake_plan(raw_dir, target_dir, archive_dir, extract_zips=True, apply_replacements=True)
        self.assertTrue(len(res["actions"]) >= 1)
        self.assertTrue((archive_dir / "4.补充材料.zip").is_file())
        self.assertTrue((target_dir / "4.补充材料" / "教材目录" / "封面.txt").is_file())

        # 将含 1 张空白图 + 1 张 EXIF 旋转图的散图合并成 PDF
        blank_img = self.root / "blank.png"
        Image.new("RGB", (200, 200), (255, 255, 255)).save(blank_img)
        exif_img = self.root / "upright.jpg"
        im = Image.new("RGB", (300, 150), (50, 100, 150))
        ex = im.getexif()
        ex[274] = 6  # 旋转后为 150x300
        im.save(exif_img, format="JPEG", exif=ex.tobytes())

        merged_pdf = self.root / "merged.pdf"
        merge_res = merge_images_to_pdf([blank_img, exif_img], merged_pdf)
        self.assertEqual(merge_res["pages_kept"], 1)
        self.assertEqual(merge_res["skipped_blank"], ["blank.png"])
        with pymupdf.open(merged_pdf) as pdf:
            self.assertEqual(len(pdf), 1)
            self.assertEqual((round(pdf[0].rect.width), round(pdf[0].rect.height)), (150, 300))


if __name__ == "__main__":
    unittest.main()
