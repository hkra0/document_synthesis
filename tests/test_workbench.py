# -*- coding: utf-8 -*-
"""低门槛图形工作台、自然语言排障提示与回归修复单元测试。"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import threading
import time
import unittest
import urllib.error
import urllib.request
import zipfile

from docx import Document
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tests"))

from lib.office import NullBackend, set_backend
from lib.ui_server import create_server
from lib.user_messages import (
    build_delivery_verdict,
    translate_diagnostic_finding,
    translate_error,
    translate_office_status,
)
from lib.workbench import WorkbenchService, sanitize_project_name


def _make_docx(path: Path, paragraphs, headings=()):
    doc = Document()
    for level, text in headings:
        doc.add_heading(text, level=level)
    for text in paragraphs:
        doc.add_paragraph(text)
    doc.save(str(path))


def _wait_for_job(service: WorkbenchService, job_id: str, timeout: float = 30.0):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        job = service.get_job(job_id)
        if job["status"] in ("succeeded", "failed"):
            return job
        time.sleep(0.1)
    raise TimeoutError(f"Job {job_id} did not finish within {timeout}s")


class UserMessagesTests(unittest.TestCase):
    def test_translate_known_errors_into_actionable_chinese(self):
        cases = [
            ("无法替换交付文件（目标文件可能正在 Word 中打开）: a.docx", "file_locked"),
            ("AppleScript 失败 (-1708) Grant File Access", "grant_file_access"),
            ("当前运行构建的应用尚未获准控制 Microsoft Word (-1743)", "macos_automation_permission"),
            ("Word 以受保护视图打开了文件", "protected_view"),
            ("等待 Microsoft Word 响应超时", "office_timeout"),
            ("无法作为有效 DOCX 包读取 空占位.docx: BadZipFile", "corrupt_docx"),
            ("文档未包含各级标题，无法生成目录", "no_headings_for_toc"),
            ("字体 仿宋_GB2312 本机缺失，声明的回退字体也都没有安装", "font_missing"),
            ("发现空白页: 第 [2] 页", "layout_qa_failed"),
        ]
        for raw, expected_cat in cases:
            g = translate_error(raw)
            self.assertEqual(g.category, expected_cat, raw)
            self.assertTrue(g.title)
            self.assertTrue(g.steps)
            self.assertEqual(g.raw_detail, raw)

        corrupt = translate_error("DOCX 文件为空（0 字节占位文件）: 空占位.docx")
        self.assertEqual(corrupt.culprit_file, "空占位.docx")
        self.assertIn("空占位.docx", corrupt.title)

    def test_diagnostic_translation_hides_raw_xml_jargon(self):
        finding = {
            "file": "/tmp/cover.docx",
            "category": "heading_keep_next_missing",
            "severity": "info",
            "detail": "小标题 '文档合成' 未设置 keepNext",
            "suggestion": "启用 keepNext",
        }
        card = translate_diagnostic_finding(finding)
        self.assertNotIn("keepNext", card["title"])
        self.assertNotIn("keepNext", card["summary"])
        self.assertNotIn("keepNext", card["action"])
        self.assertEqual(card["file"], "cover.docx")

    def test_delivery_verdict_honestly_separates_exact_draft_and_failed(self):
        exact = build_delivery_verdict(fidelity="exact", smoke_passed=True, body_paragraphs_checked=12)
        self.assertEqual(exact["level"], "exact")
        self.assertTrue(exact["verified_page_numbers"])
        self.assertFalse(exact["is_draft"])

        draft = build_delivery_verdict(
            fidelity="draft",
            smoke_passed=True,
            has_cross_file_toc=True,
            body_paragraphs_checked=12,
        )
        self.assertEqual(draft["level"], "draft")
        self.assertFalse(draft["verified_page_numbers"])
        self.assertTrue(draft["is_draft"])
        joined_steps = "\n".join(draft["next_steps"])
        self.assertIn("F9", joined_steps)
        self.assertIn("跨文件", joined_steps)

        failed = build_delivery_verdict(fidelity="draft", smoke_passed=False, smoke_message="校验未通过")
        self.assertEqual(failed["level"], "warning")
        self.assertFalse(failed["verified_page_numbers"])
        self.assertNotIn("F9", "\n".join(failed["next_steps"]))

    def test_office_status_translation(self):
        ok = translate_office_status(True, "exact", "Automation 探针成功", "mac-word")
        self.assertEqual(ok.severity, "ok")
        draft = translate_office_status(False, "unsupported", "未启用 Word", "none")
        self.assertEqual(draft.severity, "warning")
        self.assertEqual(draft.category, "draft_only")


class WorkbenchServiceTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.work_root = Path(self.tmp.name) / "wb"
        self.service = WorkbenchService(work_root=self.work_root, repo_root=ROOT)
        set_backend(NullBackend())
        self.addCleanup(lambda: set_backend(None))

    def test_sanitize_project_name(self):
        self.assertEqual(sanitize_project_name("  CON  "), "doc_CON")
        self.assertEqual(sanitize_project_name("a/b:c*d?. "), "a_b_c_d_")
        self.assertEqual(sanitize_project_name("..."), "材料汇编")

    def test_reorder_and_exclude_auto_renumbers_without_overwriting_children(self):
        """回归 L1-1 / L2-1 / L3-1：排除坏文件与重排后自动顺排、子标题不被父目录覆盖、smoke_test 通过。"""
        src = Path(self.tmp.name) / "messy"
        src.mkdir()
        _make_docx(src / "1_工作总结.docx", ["年度工作总结正文内容。"])
        (src / "2_空占位.docx").write_bytes(b"")
        sub = src / "3_活动照片"
        sub.mkdir()
        _make_docx(sub / "照片说明.docx", ["现场照片说明内容。"])

        before_sha = hashlib.sha256((src / "1_工作总结.docx").read_bytes()).hexdigest()

        # 初次载入因 0 字节文件阻断并标出 broken_files
        initial = self.service.create_session_from_local_path(str(src))
        self.assertFalse(initial["can_build"])
        self.assertEqual(initial["plan_error"]["culprit_file"], "2_空占位.docx")
        self.assertEqual([b["rel"] for b in initial["broken_files"]], ["2_空占位.docx"])

        # 排除 0 字节文件并把“3_活动照片”调到“1_工作总结”前面
        opts = {
            "project_name": "测试重排汇编",
            "style_preset": "clean",
            "ignore_nodes": ["2_空占位.docx"],
            "tree_order": ["3_活动照片", "1_工作总结.docx"],
            "allow_draft": True,
        }
        inspected = self.service.inspect_session(initial["session_id"], opts)
        self.assertTrue(inspected["can_build"])
        titles = [node["title"] for node in inspected["outline"]]
        # 必须顺排为 一、活动照片 → 1. 照片说明 → 二、工作总结（子文件标题绝不能被覆盖为“一、活动照片”）
        self.assertEqual(titles, ["一、活动照片", "1. 照片说明", "二、工作总结"])

        job = self.service.start_build(initial["session_id"], opts)
        done = _wait_for_job(self.service, job["job_id"])
        self.assertEqual(done["status"], "succeeded", done.get("logs"))
        self.assertEqual(done["verdict"]["level"], "draft")
        self.assertEqual(len(done["deliveries"]), 1)
        self.assertTrue(done["deliveries"][0]["filename"].endswith("_draft.docx"))

        # 原始材料严格只读未改动
        self.assertEqual(hashlib.sha256((src / "1_工作总结.docx").read_bytes()).hexdigest(), before_sha)
        self.assertTrue((src / "2_空占位.docx").is_file())

    def test_single_docx_without_headings_builds_on_first_click(self):
        """回归 L1-4：无标题单篇 DOCX 默认包装为一章，首次点击即构建并通过核验。"""
        src = Path(self.tmp.name) / "纯正文通知.docx"
        _make_docx(src, ["各位老师，这是不带标题样式的纯正文文档。"])
        before_sha = hashlib.sha256(src.read_bytes()).hexdigest()

        session = self.service.create_session_from_local_path(str(src))
        self.assertTrue(session["can_build"])
        self.assertEqual(session["single_docx_headings"], 0)
        self.assertFalse(session["is_single_docx_mode"])

        job = self.service.start_build(session["session_id"], {"allow_draft": True})
        done = _wait_for_job(self.service, job["job_id"])
        self.assertEqual(done["status"], "succeeded", done.get("logs"))
        self.assertEqual(hashlib.sha256(src.read_bytes()).hexdigest(), before_sha)

        # 切到 docx_document 且保留目录时，应在计划阶段提前友好阻断
        blocked = self.service.inspect_session(
            session["session_id"],
            {"single_docx_mode": "docx_document", "include_toc": True},
        )
        self.assertFalse(blocked["can_build"])
        self.assertEqual(blocked["plan_error"]["category"], "no_headings_for_toc")

    def test_unpack_gb18030_zip_and_merge_images_keep_originals_readonly(self):
        src = Path(self.tmp.name) / "raw_dir"
        src.mkdir()
        inner = io.BytesIO()
        doc = Document()
        doc.add_paragraph("压缩包里的中文文件正文。")
        doc.save(inner)

        gb_name = "获奖证明.docx"
        gb_bytes = gb_name.encode("gb18030")
        placeholder = "X" * (len(gb_bytes) - 5) + ".docx"
        zpath = src / "补充材料.zip"
        with zipfile.ZipFile(zpath, "w") as zf:
            zf.writestr(placeholder, inner.getvalue())
        zpath.write_bytes(zpath.read_bytes().replace(placeholder.encode("ascii"), gb_bytes))

        img_dir = src / "散页图"
        img_dir.mkdir()
        for i in range(3):
            Image.new("RGB", (200, 150), (40 + i * 20, 80, 120)).save(img_dir / f"p{i}.jpg")
        Image.new("RGB", (200, 150), (255, 255, 255)).save(img_dir / "blank.jpg")

        session = self.service.create_session_from_local_path(str(src))
        self.assertEqual(len(session["intake"]["archives"]), 1)
        self.assertEqual(len(session["intake"]["multi_image_folders"]), 1)

        unpack_res = self.service.unpack_zips(session["session_id"])
        self.assertEqual(unpack_res["extracted_files"], 1)
        merge_res = self.service.merge_folder_images(session["session_id"], "散页图")
        self.assertEqual(merge_res["pages_kept"], 3)
        self.assertEqual(merge_res["skipped_blank"], ["blank.jpg"])

        # 原始目录里的 ZIP 和原图都完好保留
        self.assertTrue(zpath.is_file())
        self.assertTrue((img_dir / "blank.jpg").is_file())

        inspected = self.service.inspect_session(session["session_id"])
        self.assertTrue(inspected["can_build"])
        titles = [n["title"] for n in inspected["outline"]]
        self.assertTrue(any("获奖证明" in t for t in titles), titles)

    def test_exact_backend_build_and_auto_smoke_succeed(self):
        from test_office_backends import FakeOfficeBackend

        set_backend(FakeOfficeBackend(fidelity="exact"))
        session = self.service.create_session_from_demo("minimal-demo")
        self.assertTrue(session["can_build"])
        job = self.service.start_build(session["session_id"], {"allow_draft": False})
        done = _wait_for_job(self.service, job["job_id"])
        self.assertEqual(done["status"], "succeeded", done.get("logs"))
        self.assertEqual(done["verdict"]["level"], "exact")
        self.assertTrue(done["verdict"]["verified_page_numbers"])
        self.assertEqual(done["deliveries"][0]["filename"], "demo_complete.docx")


class WorkbenchHTTPServerTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        set_backend(NullBackend())
        self.addCleanup(lambda: set_backend(None))
        self.service = WorkbenchService(work_root=Path(self.tmp.name) / "wb", repo_root=ROOT)
        self.token = "test-csrf-token-123456"
        self.server, self.url = create_server(port=0, service=self.service, token=self.token)
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        self.addCleanup(self._stop_server)

    def _stop_server(self):
        self.server.shutdown()
        self.server.server_close()

    def _req(self, method: str, path: str, body=None, headers=None):
        data = None if body is None else (body if isinstance(body, bytes) else json.dumps(body).encode("utf-8"))
        req = urllib.request.Request(f"{self.url}{path}", data=data, method=method, headers=headers or {})
        with urllib.request.urlopen(req, timeout=15) as resp:
            return resp.status, resp.read()

    def test_index_injects_token_and_post_requires_csrf_token(self):
        status, html_bytes = self._req("GET", "/")
        self.assertEqual(status, 200)
        html_text = html_bytes.decode("utf-8")
        self.assertIn(self.token, html_text)
        self.assertNotIn("__WORKBENCH_TOKEN__", html_text)

        # 不带 Token 的 POST 必须被 403 拦截
        with self.assertRaises(urllib.error.HTTPError) as ctx:
            self._req("POST", "/api/sessions/demo", {"demo_id": "minimal-demo"})
        self.assertEqual(ctx.exception.code, 403)
        ctx.exception.close()

        # 带正确 Token 可正常加载示例并导出配置
        status, raw = self._req(
            "POST",
            "/api/sessions/demo",
            {"demo_id": "minimal-demo"},
            headers={"Content-Type": "application/json", "X-Workbench-Token": self.token},
        )
        self.assertEqual(status, 200)
        payload = json.loads(raw.decode("utf-8"))
        self.assertTrue(payload["can_build"])

        m_status, m_bytes = self._req("GET", f"/api/sessions/{payload['session_id']}/manifest")
        self.assertEqual(m_status, 200)
        self.assertIn("Document Synthesis Demo", m_bytes.decode("utf-8"))

    def test_upload_rejects_path_traversal_and_builds(self):
        doc_buf = io.BytesIO()
        doc = Document()
        doc.add_paragraph("通过 HTTP 上传测试的正文内容。")
        doc.save(doc_buf)
        b64 = base64.b64encode(doc_buf.getvalue()).decode("ascii")

        status, raw = self._req(
            "POST",
            "/api/sessions/upload",
            {"files": [{"path": "../../etc/evil.docx", "content_base64": b64}]},
            headers={"Content-Type": "application/json", "X-Workbench-Token": self.token},
        )
        self.assertEqual(status, 200)
        session = json.loads(raw.decode("utf-8"))
        # 路径穿越前缀已被剥离，且只落在工作台隔离目录内
        self.assertTrue(Path(session["source_path"]).resolve().is_relative_to(self.service.work_root))
        self.assertTrue(session["can_build"])

    def test_cli_ui_flag_mutual_exclusion(self):
        res = subprocess.run(
            [sys.executable, "synthesize.py", "--ui", "--plan"],
            cwd=ROOT,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        self.assertNotEqual(res.returncode, 0)
        self.assertIn("混用", res.stderr + res.stdout)


if __name__ == "__main__":
    unittest.main()
