# -*- coding: utf-8 -*-
"""面向普通用户的图形工作台核心服务层（零新增第三方依赖）。

职责：
1. 隔离会话管理：所有上传文件、解压结果、合成 PDF、生成配置与交付物默认落在
   ``output/.workbench/sessions/<session_id>/``，严格保证用户原始材料只读。
2. 零 JSON 配置桥接：把前端简单直观的选项（排序、排除、改名、封面、预设版式、
   完整/拆分交付、字体回退）转换为标准的 v2/v3 manifest 契约，直接驱动既有的
   ``UnifiedSynthesizer.plan()``、``UnifiedSynthesizer.synthesize()`` 与 ``smoke_test.test_project()``。
3. 自动体检与预处理：复用 ``lib/office``、``lib/fonts``、``lib/intake`` 与
   ``lib/source_diagnostics``，并通过 ``lib/user_messages`` 输出普通用户可懂的结论。

平台隔离约定（tests/test_office_backends.py）：本模块不直接引用底层自动化命令或
小写平台常量，跨平台分支统一使用 ``platform.system()``。
"""

from __future__ import annotations

import contextlib
import copy
import io
import json
import os
from pathlib import Path
import platform
import re
import shutil
import subprocess
import sys
import threading
import time
import uuid
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

from .config import ConfigError, DEFAULT_FONTS, DEFAULT_PAGE_SETUP, load_project_config
from .drafting import ALLOW_DRAFT_ENV, DRAFT_METADATA_NAME, build_fidelity, draft_filename
from .engine import BuildError, UnifiedSynthesizer
from .fonts import (
    DEFAULT_LEGACY_FONT_FALLBACKS,
    FONT_FALLBACKS_ENV,
    MISSING,
    font_report,
    installed_fonts,
    normalize_font_name,
    required_fonts,
)
from .intake import inspect_staging_directory, merge_images_to_pdf, safe_extract_zip
from .office import get_backend
from .scanner import CN_NUMS, SUPPORTED_EXTENSIONS, format_node_title, parse_sort_key_and_title, scan_directory_to_tree
from .source_diagnostics import analyze_project_sources
from .user_messages import (
    build_delivery_verdict,
    translate_diagnostic_finding,
    translate_error,
    translate_office_status,
)

REPO_ROOT = Path(__file__).resolve().parent.parent
WORKBENCH_ROOT = REPO_ROOT / "output" / ".workbench"
SESSIONS_ROOT = WORKBENCH_ROOT / "sessions"

# 合法的排版风格选项（经过实测验证）
STYLE_PRESETS: List[Dict[str, Any]] = [
    {
        "id": "official",
        "name": "公文标准版式",
        "badge": "默认推荐",
        "description": "A4 规格，公文标准页边距，方正小标宋/黑体/楷体/仿宋，适合申报、验收、印证汇编。",
        "supports_all_sources": True,
        "schema_version": 2,
    },
    {
        "id": "clean",
        "name": "通用简洁版式（免商业字体）",
        "badge": "系统自带字体",
        "description": "A4 常规页边距，只使用系统自带的宋体、黑体、楷体，不依赖商业公文字体。",
        "supports_all_sources": True,
        "schema_version": 2,
    },
    {
        "id": "academic",
        "name": "学术论文规范",
        "badge": "带格式审计",
        "description": "宋体正文 1.5 倍行距、黑体各级标题、2.5 cm 页边距，适合含 Word 正文的论文或专题报告。",
        "supports_all_sources": False,  # v3 要求至少包含一份 DOCX 正文
        "schema_version": 3,
    },
]

CLEAN_PAGE_SETUP = {
    "width_cm": 21.0,
    "height_cm": 29.7,
    "margin_top_cm": 2.54,
    "margin_bottom_cm": 2.54,
    "margin_left_cm": 3.18,
    "margin_right_cm": 3.18,
}

CLEAN_FONTS = {
    "title": "黑体",
    "h1": "黑体",
    "h2": "楷体",
    "h3": "宋体",
    "body": "宋体",
    "en": "Times New Roman",
}

BUILTIN_DEMOS: List[Dict[str, Any]] = [
    {
        "id": "chinese-demo",
        "name": "中文材料汇编示例",
        "subtitle": "含定制封面、3 份中文 Word 文档与自动目录，最适合首次体验",
        "source": REPO_ROOT / "examples" / "chinese-demo" / "source",
        "manifest": REPO_ROOT / "examples" / "chinese-demo" / "manifest.json",
    },
    {
        "id": "minimal-demo",
        "name": "最小双文档示例",
        "subtitle": "2 份轻量 Word 文档，构建速度最快",
        "source": REPO_ROOT / "examples" / "minimal-demo" / "source",
        "manifest": REPO_ROOT / "examples" / "minimal-demo" / "manifest.json",
    },
    {
        "id": "custom-format-demo",
        "name": "单篇学术稿件示例",
        "subtitle": "单份 Word 稿件自动按学术格式包重排并生成目录",
        "source": REPO_ROOT / "examples" / "custom-format-demo" / "manuscript.docx",
        "manifest": REPO_ROOT / "examples" / "custom-format-demo" / "manifest.json",
    },
]

_SAFE_NAME_FORBIDDEN = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def sanitize_project_name(raw_name: str, fallback: str = "材料汇编") -> str:
    """把任意文件夹名或用户输入清理为合法且安全的单级项目名。"""
    cleaned = _SAFE_NAME_FORBIDDEN.sub("_", str(raw_name or "")).strip(" .")
    while cleaned.startswith((".", "~$")):
        cleaned = cleaned.lstrip(".").lstrip("~$").strip(" .")
    if not cleaned:
        cleaned = fallback
    upper_stem = cleaned.split(".")[0].strip().upper()
    if upper_stem in {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}:
        cleaned = f"doc_{cleaned}"
    return cleaned[:80]


def _safe_relative_parts(raw_rel: str) -> List[str]:
    """清理上传文件的相对路径，阻止路径穿越与隐藏垃圾文件。"""
    normalized = str(raw_rel or "").replace("\\", "/").strip("/")
    parts: List[str] = []
    for part in normalized.split("/"):
        piece = part.strip()
        if not piece or piece in (".", ".."):
            continue
        if piece == "__MACOSX" or piece.startswith("._") or piece in (".DS_Store", "Thumbs.db"):
            return []
        safe_piece = _SAFE_NAME_FORBIDDEN.sub("_", piece).strip()
        if not safe_piece or safe_piece in (".", ".."):
            continue
        parts.append(safe_piece)
    return parts


@contextlib.contextmanager
def _scoped_build_env(use_font_fallbacks: bool, allow_draft: bool, updatable_toc: bool = False):
    """在单次计划或构建调用内临时设置引擎环境变量，调用结束后精确恢复。"""
    from .updatable_toc import UPDATABLE_TOC_ENV

    saved_fonts = os.environ.get(FONT_FALLBACKS_ENV)
    saved_draft = os.environ.get(ALLOW_DRAFT_ENV)
    saved_toc = os.environ.get(UPDATABLE_TOC_ENV)
    try:
        if use_font_fallbacks:
            os.environ[FONT_FALLBACKS_ENV] = "1"
        else:
            os.environ.pop(FONT_FALLBACKS_ENV, None)
        if allow_draft:
            os.environ[ALLOW_DRAFT_ENV] = "1"
        else:
            os.environ.pop(ALLOW_DRAFT_ENV, None)
        if updatable_toc:
            os.environ[UPDATABLE_TOC_ENV] = "1"
        else:
            os.environ.pop(UPDATABLE_TOC_ENV, None)
        yield
    finally:
        if saved_fonts is None:
            os.environ.pop(FONT_FALLBACKS_ENV, None)
        else:
            os.environ[FONT_FALLBACKS_ENV] = saved_fonts
        if saved_draft is None:
            os.environ.pop(ALLOW_DRAFT_ENV, None)
        else:
            os.environ[ALLOW_DRAFT_ENV] = saved_draft
        if saved_toc is None:
            os.environ.pop(UPDATABLE_TOC_ENV, None)
        else:
            os.environ[UPDATABLE_TOC_ENV] = saved_toc


def _has_powerpoint_mac() -> bool:
    return Path("/Applications/Microsoft PowerPoint.app").exists()


def inspect_environment() -> Dict[str, Any]:
    """执行与 synthesize.py --doctor 等价的环境检查，返回结构化结果与大白话提示。"""
    py_ok = sys.version_info >= (3, 10)
    deps = []
    dep_ok = py_ok
    for module_name, label in (
        ("docx", "Word 文档处理 (python-docx)"),
        ("pymupdf", "PDF 高清渲染 (PyMuPDF)"),
        ("PIL", "图片处理与方向校正 (Pillow)"),
        ("pypdf", "PDF 结构读取 (pypdf)"),
        ("lxml", "文档结构校验 (lxml)"),
    ):
        try:
            __import__(module_name)
            deps.append({"module": module_name, "label": label, "ok": True})
        except ImportError:
            deps.append({"module": module_name, "label": label, "ok": False})
            dep_ok = False

    backend = get_backend()
    probe_stat = backend.probe()
    office_exact = bool(probe_stat.available and probe_stat.fidelity == "exact")
    details = dict(probe_stat.details or {})

    # 补充 PowerPoint 可用性状态（macOS 上 --doctor 未检查，工作台提前友好提示）
    if "powerpoint_registered" in details:
        ppt_available: Optional[bool] = bool(details["powerpoint_registered"])
    elif platform.system() == "Darwin":
        ppt_available = _has_powerpoint_mac()
    else:
        ppt_available = None

    word_font_names = None
    read_font_names = getattr(backend, "font_names", None)
    if office_exact and callable(read_font_names):
        try:
            word_font_names = read_font_names()
        except Exception:
            word_font_names = None

    from .config import ProjectConfig
    default_fonts = font_report(ProjectConfig(project_dir=Path("default")), word_font_names=word_font_names)
    missing_default_fonts = [
        item["name"] for item in default_fonts.get("fonts", []) if item.get("status") == MISSING
    ]

    if not dep_ok:
        exit_code = 1
        mode = "broken"
    elif office_exact:
        exit_code = 0
        mode = "exact"
    else:
        exit_code = 2
        mode = "draft_only"

    office_guidance = translate_office_status(
        probe_stat.available,
        probe_stat.fidelity,
        probe_stat.reason,
        backend.name,
        details=details,
    )

    return {
        "mode": mode,
        "doctor_exit_code": exit_code,
        "platform": platform.system(),
        "python_version": sys.version.split()[0],
        "python_ok": py_ok,
        "dependencies_ok": dep_ok,
        "dependencies": deps,
        "office": {
            "backend": backend.name,
            "available": probe_stat.available,
            "exact_ready": office_exact,
            "fidelity": probe_stat.fidelity,
            "reason": probe_stat.reason,
            "powerpoint_available": ppt_available,
            "details": details,
        },
        "office_guidance": office_guidance.to_dict(),
        "default_fonts": {
            "all_installed": len(missing_default_fonts) == 0 and bool(default_fonts.get("index_complete")),
            "missing": missing_default_fonts,
            "report": default_fonts,
        },
        "checked_at": time.strftime("%H:%M:%S"),
    }


def list_available_sources(repo_root: Path = REPO_ROOT) -> Dict[str, Any]:
    """列出内置匿名示例与 input/ 下已有的本地项目，供普通用户一键打开。"""
    demos = []
    for item in BUILTIN_DEMOS:
        src = item["source"]
        if src.exists():
            demos.append({
                "id": item["id"],
                "name": item["name"],
                "subtitle": item["subtitle"],
                "source_path": str(src),
                "manifest_path": str(item["manifest"]) if item["manifest"].is_file() else None,
                "is_file": src.is_file(),
            })

    input_dir = repo_root / "input"
    local_projects = []
    if input_dir.is_dir():
        for entry in sorted(input_dir.iterdir()):
            if entry.name.startswith((".", "~$")) or entry.name in ("__pycache__", "archived"):
                continue
            if entry.is_dir():
                file_count = sum(
                    1 for p in entry.rglob("*")
                    if p.is_file() and not p.name.startswith((".", "~$"))
                )
                if file_count == 0:
                    continue
                local_projects.append({
                    "name": entry.name,
                    "source_path": str(entry.resolve()),
                    "kind": "folder",
                    "file_count": file_count,
                    "has_manifest": (entry / "manifest.json").is_file(),
                })
            elif entry.is_file() and entry.suffix.lower() == ".docx":
                local_projects.append({
                    "name": entry.stem,
                    "source_path": str(entry.resolve()),
                    "kind": "docx",
                    "file_count": 1,
                    "has_manifest": False,
                })

    return {
        "demos": demos,
        "local_projects": local_projects,
        "style_presets": STYLE_PRESETS,
    }


def _inspect_single_docx_headings(docx_path: Path) -> int:
    """只读探测单份 DOCX 内是否包含可识别标题，用于智能推荐单文档模式。"""
    try:
        from .docx_inspector import inspect_docx
        from .role_mapper import RoleMapper

        inspection = inspect_docx(docx_path)
        assignments = RoleMapper().map_inspection(inspection)
        return sum(1 for item in assignments if item.role.startswith("heading."))
    except Exception:
        return 0


def _font_fallback_preview(config: Any) -> Dict[str, Any]:
    """在不修改配置的前提下，计算缺失字体与可行的系统替代方案预览。"""
    idx = installed_fonts()
    rep = font_report(config, index=idx)
    missing = [item["name"] for item in rep.get("fonts", []) if item.get("status") == MISSING]
    declared = dict(getattr(config, "font_fallbacks", None) or DEFAULT_LEGACY_FONT_FALLBACKS)
    normalized_declared = {normalize_font_name(k): v for k, v in declared.items()}

    candidates_preview = []
    all_missing_have_fallback = True
    for name in missing:
        cands = normalized_declared.get(normalize_font_name(name), ())
        matched = next((c for c in cands if idx.lookup(c)), None)
        if matched is None:
            all_missing_have_fallback = False
        candidates_preview.append({
            "requested": name,
            "fallback": matched,
            "candidates": list(cands),
            "resolvable": matched is not None,
        })

    return {
        "index_complete": bool(rep.get("index_complete")),
        "missing_fonts": missing,
        "substitutions": list(rep.get("substitutions") or []),
        "fallbacks_enabled": bool(rep.get("fallbacks_enabled")),
        "can_enable_fallback": bool(missing) and bool(rep.get("index_complete")) and all_missing_have_fallback,
        "fallback_preview": candidates_preview,
        "fonts": rep.get("fonts", []),
    }


def _describe_item_type(item_type: str) -> str:
    return {
        "folder": "分组文件夹",
        "docx": "Word 文档",
        "docx_outline": "Word 章节",
        "docx_document": "单篇 Word",
        "embedded_heading": "文内标题",
        "highlighted_docx": "高亮标题 Word",
        "pdf": "PDF 文档",
        "pptx": "PPT 演示",
        "image": "图片",
    }.get(item_type, item_type or "材料")


def _extract_smoke_paragraph_count(log_text: str) -> Optional[int]:
    counts = [int(m) for m in re.findall(r"正文文字核验:\s*(\d+)\s*段", log_text or "")]
    return sum(counts) if counts else None


class WorkbenchService:
    """管理所有工作台会话、配置编译、只读预览、一键整理与异步构建核验。"""

    def __init__(self, work_root: Optional[Path] = None, repo_root: Path = REPO_ROOT) -> None:
        self.repo_root = Path(repo_root).resolve()
        self.work_root = Path(work_root).resolve() if work_root else (self.repo_root / "output" / ".workbench").resolve()
        self.sessions_root = self.work_root / "sessions"
        self.sessions_root.mkdir(parents=True, exist_ok=True)
        self._lock = threading.RLock()
        self._build_lock = threading.Lock()
        self._sessions: Dict[str, Dict[str, Any]] = {}
        self._jobs: Dict[str, Dict[str, Any]] = {}
        self._env_cache: Optional[Dict[str, Any]] = None

    # ------------------------------------------------------------------
    # 环境检查（带缓存与手动刷新）
    # ------------------------------------------------------------------

    def get_environment(self, refresh: bool = False) -> Dict[str, Any]:
        with self._lock:
            if not refresh and self._env_cache is not None:
                return copy.deepcopy(self._env_cache)
        result = inspect_environment()
        with self._lock:
            self._env_cache = copy.deepcopy(result)
        return result

    # ------------------------------------------------------------------
    # 会话创建与材料导入（只读保护）
    # ------------------------------------------------------------------

    def _new_session_record(
        self,
        *,
        origin: str,
        label: str,
        source_path: Path,
        base_manifest_path: Optional[Path] = None,
        is_staged_copy: bool = False,
        default_project_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        sid = uuid.uuid4().hex[:12]
        session_dir = self.sessions_root / sid
        session_dir.mkdir(parents=True, exist_ok=True)
        (session_dir / "output").mkdir(exist_ok=True)

        source_path = source_path.resolve()
        # 探测是否有既有项目配置（显式 manifest / 目录内 manifest.json / profiles / manifests）
        detected_manifest = base_manifest_path.resolve() if base_manifest_path and base_manifest_path.is_file() else None
        if detected_manifest is None:
            try:
                cfg_dir = source_path if source_path.is_dir() else source_path.parent
                probe_cfg = load_project_config(cfg_dir, None, project_name=sanitize_project_name(source_path.stem))
                if probe_cfg.manifest_path and probe_cfg.manifest_path.is_file():
                    detected_manifest = probe_cfg.manifest_path
            except ConfigError:
                detected_manifest = None

        inferred_name = default_project_name or source_path.stem
        if detected_manifest is not None:
            try:
                raw_m = json.loads(detected_manifest.read_text(encoding="utf-8"))
                if isinstance(raw_m, dict) and isinstance(raw_m.get("project_name"), str) and raw_m["project_name"].strip():
                    inferred_name = raw_m["project_name"].strip()
            except Exception:
                pass

        record = {
            "session_id": sid,
            "session_dir": str(session_dir),
            "origin": origin,  # "upload" | "demo" | "local"
            "label": label,
            "source_path": str(source_path),
            "base_manifest_path": str(detected_manifest) if detected_manifest else None,
            "is_staged_copy": is_staged_copy,
            "custom_cover_path": None,
            "default_project_name": sanitize_project_name(inferred_name),
            "created_at": time.time(),
        }
        with self._lock:
            self._sessions[sid] = record
        return record

    def _get_session(self, session_id: str) -> Dict[str, Any]:
        with self._lock:
            rec = self._sessions.get(session_id)
            if rec is None:
                raise KeyError("工作区会话已过期或不存在，请重新选择或拖入材料。")
            return dict(rec)

    def create_session_from_demo(self, demo_id: str) -> Dict[str, Any]:
        demo = next((d for d in BUILTIN_DEMOS if d["id"] == demo_id), None)
        if demo is None or not demo["source"].exists():
            raise ValueError(f"未找到内置示例: {demo_id}")
        rec = self._new_session_record(
            origin="demo",
            label=demo["name"],
            source_path=demo["source"],
            base_manifest_path=demo["manifest"] if demo["manifest"].is_file() else None,
            is_staged_copy=False,
        )
        return self.inspect_session(rec["session_id"])

    def create_session_from_local_path(
        self,
        raw_path: str,
        manifest_path: Optional[str] = None,
    ) -> Dict[str, Any]:
        text = str(raw_path or "").strip()
        if not text:
            raise ValueError("请输入或选择一个存在的文件夹或 Word 文件路径。")
        src = Path(text).expanduser().resolve()
        if not src.exists():
            raise ValueError(f"找不到这个路径：{src}")
        if src.is_file() and src.suffix.lower() not in SUPPORTED_EXTENSIONS and src.suffix.lower() != ".zip":
            raise ValueError(f"暂不支持单独处理 {src.suffix} 文件，请选择文件夹或 .docx / .pdf / .jpg / .zip。")
        if src.is_file() and src.suffix.lower() == ".zip":
            # 单个 ZIP 文件自动复制到隔离区再引导解压，绝不改动原 ZIP
            return self.create_session_from_uploads([(src.name, src.read_bytes())], label=src.stem)

        m_path = Path(manifest_path).expanduser().resolve() if manifest_path else None
        if m_path is not None and not m_path.is_file():
            raise ValueError(f"指定的配置文件不存在：{m_path}")

        rec = self._new_session_record(
            origin="local",
            label=src.name,
            source_path=src,
            base_manifest_path=m_path,
            is_staged_copy=False,
        )
        return self.inspect_session(rec["session_id"])

    def init_upload_session(self, label: Optional[str] = None, session_id: Optional[str] = None) -> Dict[str, Any]:
        """初始化或复用一个隔离上传会话，供逐文件流式上传使用。"""
        if session_id:
            rec = self._ensure_staged_copy(session_id)
            return {"session_id": rec["session_id"], "label": rec["label"]}
        sid = uuid.uuid4().hex[:12]
        session_dir = self.sessions_root / sid
        staging_input = session_dir / "input"
        staging_input.mkdir(parents=True, exist_ok=True)
        (session_dir / "output").mkdir(exist_ok=True)
        display_label = str(label or "材料汇编").strip() or "材料汇编"
        rec = {
            "session_id": sid,
            "session_dir": str(session_dir),
            "origin": "upload",
            "label": display_label,
            "source_path": str(staging_input.resolve()),
            "base_manifest_path": None,
            "is_staged_copy": True,
            "custom_cover_path": None,
            "default_project_name": sanitize_project_name(display_label),
            "created_at": time.time(),
        }
        with self._lock:
            self._sessions[sid] = rec
        return {"session_id": sid, "label": display_label}

    def add_uploaded_file(self, session_id: str, raw_rel_path: str, payload: bytes) -> Dict[str, Any]:
        """写入单个上传文件到会话隔离 input 目录（防穿越、忽略系统垃圾文件）。"""
        rec = self._ensure_staged_copy(session_id)
        staging_input = Path(rec["source_path"]).resolve()
        parts = _safe_relative_parts(raw_rel_path)
        if not parts:
            return {"skipped": True, "rel_path": ""}
        target = (staging_input / Path(*parts)).resolve()
        if not target.is_relative_to(staging_input):
            raise ValueError("文件路径非法。")
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(payload)
        if target.name == "manifest.json" and target.parent == staging_input:
            with self._lock:
                self._sessions[session_id]["base_manifest_path"] = str(target)
        return {"skipped": False, "rel_path": Path(*parts).as_posix(), "size_bytes": len(payload)}

    def finalize_upload_session(self, session_id: str, label: Optional[str] = None) -> Dict[str, Any]:
        """上传结束后整理单层外壳目录（如拖入整个文件夹时拍平冗余外层），并返回完整预览。"""
        rec = self._get_session(session_id)
        staging_input = Path(rec["source_path"]).resolve()
        top_entries = [p for p in staging_input.iterdir() if not p.name.startswith(".")]
        if len(top_entries) == 1 and top_entries[0].is_dir():
            only_dir = top_entries[0]
            # 只有外层文件夹名尚作为默认项目名时，采用它作为项目名并拍平
            folder_name = only_dir.name
            for child in list(only_dir.iterdir()):
                shutil.move(str(child), str(staging_input / child.name))
            try:
                only_dir.rmdir()
            except OSError:
                pass
            with self._lock:
                if self._sessions[session_id]["default_project_name"] in ("材料汇编", "upload"):
                    self._sessions[session_id]["default_project_name"] = sanitize_project_name(folder_name)
                    self._sessions[session_id]["label"] = folder_name
        elif len(top_entries) == 1 and top_entries[0].is_file():
            with self._lock:
                if self._sessions[session_id]["default_project_name"] in ("材料汇编", "upload"):
                    self._sessions[session_id]["default_project_name"] = sanitize_project_name(top_entries[0].stem)
                    self._sessions[session_id]["label"] = top_entries[0].name

        if label and label.strip():
            with self._lock:
                self._sessions[session_id]["label"] = label.strip()
                self._sessions[session_id]["default_project_name"] = sanitize_project_name(label.strip())

        uploaded_manifest = staging_input / "manifest.json"
        if uploaded_manifest.is_file():
            with self._lock:
                self._sessions[session_id]["base_manifest_path"] = str(uploaded_manifest.resolve())

        return self.inspect_session(session_id)

    def create_session_from_uploads(
        self,
        files: Sequence[Tuple[str, bytes]],
        *,
        label: Optional[str] = None,
        session_id: Optional[str] = None,
    ) -> Dict[str, Any]:
        """接收用户拖拽/选择的文件（支持保留子目录结构），写入隔离的会话 input 目录。"""
        if not files:
            raise ValueError("请至少拖入或选择一个材料文件。")

        if session_id:
            rec = self._get_session(session_id)
            if not rec["is_staged_copy"]:
                # 如果当前是只读本机目录，追加文件时先复制到隔离会话目录，保证原目录只读
                rec = self._ensure_staged_copy(session_id)
            staging_input = Path(rec["source_path"])
        else:
            sid = uuid.uuid4().hex[:12]
            session_dir = self.sessions_root / sid
            staging_input = session_dir / "input"
            staging_input.mkdir(parents=True, exist_ok=True)
            (session_dir / "output").mkdir(exist_ok=True)
            # 从上传路径推断友好默认项目名（若上传的是同一个顶层文件夹，取该文件夹名）
            top_folders = set()
            for raw_rel, _ in files:
                parts = _safe_relative_parts(raw_rel)
                if len(parts) >= 2:
                    top_folders.add(parts[0])
            if label:
                inferred = label
            elif len(top_folders) == 1:
                inferred = next(iter(top_folders))
            elif len(files) == 1:
                inferred = Path(files[0][0]).stem
            else:
                inferred = "材料汇编"

            rec = {
                "session_id": sid,
                "session_dir": str(session_dir),
                "origin": "upload",
                "label": inferred,
                "source_path": str(staging_input.resolve()),
                "base_manifest_path": None,
                "is_staged_copy": True,
                "custom_cover_path": None,
                "default_project_name": sanitize_project_name(inferred),
                "created_at": time.time(),
            }
            with self._lock:
                self._sessions[sid] = rec

        # 如果所有上传路径共享同一个外层文件夹名（如拖入整个文件夹 "申报材料/1_a.docx"），
        # 去掉这层冗余壳，避免目录里凭空多出一级总文件夹。
        cleaned_items: List[Tuple[List[str], bytes]] = []
        for raw_rel, payload in files:
            parts = _safe_relative_parts(raw_rel)
            if not parts:
                continue
            cleaned_items.append((parts, payload))
        if not cleaned_items:
            raise ValueError("上传的内容里没有有效文件（已自动跳过系统隐藏文件）。")

        if not session_id and len(cleaned_items) >= 1 and all(len(p) >= 2 for p, _ in cleaned_items):
            first_segments = {p[0] for p, _ in cleaned_items}
            if len(first_segments) == 1:
                cleaned_items = [(p[1:], data) for p, data in cleaned_items]

        written = 0
        for parts, payload in cleaned_items:
            target = (staging_input / Path(*parts)).resolve()
            if not target.is_relative_to(staging_input.resolve()):
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(payload)
            written += 1

        if written == 0:
            raise ValueError("未能保存任何有效材料文件。")

        # 检查是否上传了项目自带的 manifest.json
        uploaded_manifest = staging_input / "manifest.json"
        if uploaded_manifest.is_file():
            with self._lock:
                self._sessions[rec["session_id"]]["base_manifest_path"] = str(uploaded_manifest.resolve())

        return self.inspect_session(rec["session_id"])

    def upload_cover_template(self, session_id: str, filename: str, payload: bytes) -> Dict[str, Any]:
        """上传自定义封面模板 .docx 到会话隔离区。"""
        rec = self._get_session(session_id)
        safe_name = Path(_SAFE_NAME_FORBIDDEN.sub("_", filename or "cover_template.docx")).name
        if not safe_name.lower().endswith(".docx"):
            raise ValueError("封面模板必须是 .docx 格式的 Word 文档。")
        tpl_dir = Path(rec["session_dir"]) / "templates"
        tpl_dir.mkdir(parents=True, exist_ok=True)
        tpl_path = (tpl_dir / safe_name).resolve()
        tpl_path.write_bytes(payload)
        with self._lock:
            self._sessions[session_id]["custom_cover_path"] = str(tpl_path)
        return {"template_name": safe_name, "template_path": str(tpl_path)}

    def clear_cover_template(self, session_id: str) -> Dict[str, Any]:
        self._get_session(session_id)
        with self._lock:
            self._sessions[session_id]["custom_cover_path"] = None
        return {"cleared": True}

    def _ensure_staged_copy(self, session_id: str) -> Dict[str, Any]:
        """对只读本机来源执行整理动作（如解压 ZIP / 合并图片）前，先复制到会话隔离区。"""
        rec = self._get_session(session_id)
        if rec["is_staged_copy"]:
            return rec
        src = Path(rec["source_path"])
        staging_input = Path(rec["session_dir"]) / "input"
        if staging_input.exists():
            shutil.rmtree(staging_input)
        if src.is_dir():
            shutil.copytree(src, staging_input, ignore=shutil.ignore_patterns("~$*", ".DS_Store", "__pycache__"))
        else:
            staging_input.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, staging_input / src.name)
        with self._lock:
            self._sessions[session_id]["source_path"] = str(staging_input.resolve())
            self._sessions[session_id]["is_staged_copy"] = True
            return dict(self._sessions[session_id])

    # ------------------------------------------------------------------
    # 一键预处理工具（安全解压 ZIP / 散页图片合成 PDF — 始终只动隔离副本）
    # ------------------------------------------------------------------

    def unpack_zips(self, session_id: str) -> Dict[str, Any]:
        """在会话隔离区内安全解压所有 ZIP 压缩包（自动修复 Windows GBK 中文文件名），原包归档隔离。"""
        rec = self._ensure_staged_copy(session_id)
        staging_input = Path(rec["source_path"])
        archive_dir = Path(rec["session_dir"]) / "archived_zips"
        archive_dir.mkdir(parents=True, exist_ok=True)

        extracted_count = 0
        unpacked_archives: List[str] = []
        for zip_path in sorted(staging_input.rglob("*.zip")):
            if not zip_path.is_file() or zip_path.name.startswith((".", "~$")):
                continue
            dest = zip_path.parent / zip_path.stem
            files = safe_extract_zip(zip_path, dest)
            extracted_count += len(files)
            unpacked_archives.append(zip_path.name)
            shutil.move(str(zip_path), str(archive_dir / zip_path.name))

        # 如果解压后整个目录里只有 1 个子目录且没有别的文件，拍平这层目录减少多余层级
        top_entries = [p for p in staging_input.iterdir() if not p.name.startswith(".")]
        if len(top_entries) == 1 and top_entries[0].is_dir():
            only_dir = top_entries[0]
            for child in list(only_dir.iterdir()):
                shutil.move(str(child), str(staging_input / child.name))
            try:
                only_dir.rmdir()
            except OSError:
                pass

        return {
            "unpacked_archives": unpacked_archives,
            "extracted_files": extracted_count,
            "message": (
                f"已安全解压 {len(unpacked_archives)} 个压缩包（共 {extracted_count} 个文件，已自动修复中文文件名乱码，原压缩包未被破坏）。"
                if unpacked_archives
                else "当前材料里没有待解压的 .zip 压缩包。"
            ),
        }

    def merge_folder_images(self, session_id: str, folder_rel: str) -> Dict[str, Any]:
        """把会话隔离区中某个目录内的多张散页图片合并为单册 PDF（EXIF 自动转正 + 跳过纯白页）。"""
        rec = self._ensure_staged_copy(session_id)
        staging_input = Path(rec["source_path"]).resolve()
        target_folder = staging_input if folder_rel in ("", ".") else (staging_input / folder_rel).resolve()
        if not target_folder.is_relative_to(staging_input) or not target_folder.is_dir():
            raise ValueError("找不到要合并的图片目录。")

        image_exts = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}
        images = sorted(
            p for p in target_folder.iterdir()
            if p.is_file() and p.suffix.lower() in image_exts and not p.name.startswith((".", "~$"))
        )
        if len(images) < 2:
            raise ValueError("该目录下至少需要 2 张图片才能合并为 PDF。")

        pdf_name = f"{sanitize_project_name(target_folder.name, '图片汇编')}_图片合集.pdf"
        pdf_out = target_folder / pdf_name
        result = merge_images_to_pdf(images, pdf_out, skip_blank=True)

        archive_dir = Path(rec["session_dir"]) / "archived_images" / sanitize_project_name(folder_rel or "root", "root")
        archive_dir.mkdir(parents=True, exist_ok=True)
        for img in images:
            shutil.move(str(img), str(archive_dir / img.name))

        return {
            "pdf_name": pdf_name,
            "pages_kept": result["pages_kept"],
            "skipped_blank": result["skipped_blank"],
            "message": (
                f"已将 {len(images)} 张散页图片合并为 {pdf_name}（保留 {result['pages_kept']} 页"
                + (f"，自动跳过 {len(result['skipped_blank'])} 张纯白空白页" if result["skipped_blank"] else "")
                + "，原图已安全保留在工作区备份中）。"
            ),
        }

    # ------------------------------------------------------------------
    # 核心：零 JSON 选项 → 标准 Manifest 契约
    # ------------------------------------------------------------------

    def _resolve_effective_source(self, rec: Dict[str, Any], options: Dict[str, Any]) -> Tuple[Path, bool, int]:
        """识别来源形态（目录 vs 单份 DOCX）并探测单文档内部标题数。"""
        src = Path(rec["source_path"]).resolve()
        has_base_manifest = bool(rec.get("base_manifest_path"))
        style_preset = str(options.get("style_preset") or ("project_default" if has_base_manifest else "official"))
        single_mode = str(options.get("single_docx_mode") or "auto")

        if src.is_file() and src.suffix.lower() == ".docx":
            headings = _inspect_single_docx_headings(src)
            if has_base_manifest and style_preset == "project_default":
                return src, True, headings
            # 0 标题单篇文档（或用户明确选“整篇作为一章”）自动在隔离区包装为单文件目录，
            # 既保持原文件只读，又让用户第一次点击就能成功生成封面+目录+正文。
            if single_mode == "folder_item" or (single_mode == "auto" and headings == 0):
                wrap_dir = Path(rec["session_dir"]) / "single_wrap"
                wrap_dir.mkdir(parents=True, exist_ok=True)
                target = wrap_dir / src.name
                if not target.is_file() or target.stat().st_size != src.stat().st_size:
                    shutil.copy2(src, target)
                return wrap_dir.resolve(), False, headings
            return src, True, headings

        if src.is_dir():
            # 若用户在上传区只拖入了 1 份 .docx 文件且没有子目录和其他材料，也能智能识别为单文档候选
            visible_files = [
                p for p in src.rglob("*")
                if p.is_file()
                and not p.name.startswith((".", "~$"))
                and p.name != "manifest.json"
            ]
            if len(visible_files) == 1 and visible_files[0].suffix.lower() == ".docx" and visible_files[0].parent == src:
                headings = _inspect_single_docx_headings(visible_files[0])
                if single_mode == "docx_document" or (single_mode == "auto" and headings > 0):
                    return visible_files[0], True, headings
                return src, False, headings
        return src, False, 0

    def _has_docx_content(self, src: Path) -> bool:
        if src.is_file():
            return src.suffix.lower() == ".docx"
        return any(
            p.is_file() and p.suffix.lower() in (".docx", ".doc") and not p.name.startswith((".", "~$"))
            for p in src.rglob("*")
        )

    def _build_manifest_dict(
        self,
        rec: Dict[str, Any],
        options: Dict[str, Any],
        *,
        effective_source: Path,
        is_single_docx: bool,
        single_headings: int,
    ) -> Tuple[Optional[Dict[str, Any]], Optional[Path], List[Path], List[str]]:
        """根据前端选项构造标准 manifest 字典或复用项目原 manifest + 覆写。

        返回 ``(manifest_dict_or_None, existing_manifest_path_or_None, override_paths, notices)``。
        """
        notices: List[str] = []
        base_manifest_path = Path(rec["base_manifest_path"]) if rec.get("base_manifest_path") else None
        style_preset = str(options.get("style_preset") or ("project_default" if base_manifest_path else "official"))
        if style_preset == "project_default" and base_manifest_path is None:
            style_preset = "official"

        has_docx = self._has_docx_content(effective_source)
        if style_preset == "academic" and not has_docx:
            style_preset = "official"
            notices.append("当前材料不含 Word 文档（仅有 PDF/图片），已自动切换为支持全文件类型的“公文标准版式”。")

        project_name = sanitize_project_name(
            options.get("project_name") or rec.get("default_project_name") or effective_source.stem
        )
        include_cover = bool(options.get("include_cover", True))
        include_toc = bool(options.get("include_toc", True))
        delivery_mode = str(options.get("delivery_mode") or "complete")
        if delivery_mode not in ("complete", "split"):
            delivery_mode = "complete"

        # 组装标准 output.documents
        if delivery_mode == "split":
            if not include_toc:
                include_toc = True
                notices.append("拆分打印交付需要目录，已自动保留目录。")
            front_parts = (["cover", "toc"] if include_cover else ["toc"])
            documents = [
                {
                    "id": "front",
                    "filename": f"{project_name}_封面+目录.docx" if include_cover else f"{project_name}_目录.docx",
                    "parts": front_parts,
                    "toc": {"reference": "main", "links": "none"},
                },
                {
                    "id": "main",
                    "filename": f"{project_name}_目录+正文.docx",
                    "parts": ["toc", "body"],
                },
            ]
        else:
            parts: List[str] = []
            if include_cover:
                parts.append("cover")
            if include_toc:
                parts.append("toc")
            parts.append("body")
            documents = [
                {
                    "id": "main",
                    "filename": f"{project_name}_完整文档.docx",
                    "parts": parts,
                }
            ]

        cover_input = options.get("cover") if isinstance(options.get("cover"), dict) else {}
        custom_cover = rec.get("custom_cover_path")

        # 情况 1：沿用项目原有 manifest.json（如内置 chinese-demo、custom-format-demo 或用户 input/ 已有项目）
        if style_preset == "project_default" and base_manifest_path is not None and base_manifest_path.is_file():
            override_dict: Dict[str, Any] = {}
            base_raw = json.loads(base_manifest_path.read_text(encoding="utf-8"))
            base_version = int(base_raw.get("schema_version", 2))

            if options.get("project_name") and sanitize_project_name(options["project_name"]) != base_raw.get("project_name"):
                override_dict["project_name"] = project_name

            # 只有用户明确修改了交付方式或勾选了开关时才覆写 output.documents，保留项目原文件名
            if options.get("customize_delivery"):
                override_dict["output"] = {"documents": documents}

            # 封面覆写
            if options.get("customize_cover"):
                cov_patch: Dict[str, Any] = {}
                for field_name in ("header_title", "sub_title", "main_title", "author", "date"):
                    if field_name in cover_input and cover_input[field_name] is not None:
                        cov_patch[field_name] = str(cover_input[field_name])
                if custom_cover:
                    cov_patch["template"] = str(custom_cover)
                    if base_version >= 3:
                        cov_patch["mode"] = "template"
                if cov_patch:
                    override_dict["cover"] = cov_patch

            tree_order = [str(x) for x in (options.get("tree_order") or []) if str(x).strip()]
            ignore_nodes = [str(x) for x in (options.get("ignore_nodes") or []) if str(x).strip()]
            title_overrides = options.get("title_overrides") or {}
            if tree_order:
                override_dict["tree_order"] = tree_order
            if ignore_nodes:
                override_dict["ignore_nodes"] = ignore_nodes
            if isinstance(title_overrides, dict) and title_overrides:
                node_ov = {}
                for rel_key, new_title in title_overrides.items():
                    text = str(new_title or "").strip()
                    if text:
                        node_ov[str(rel_key)] = {"title": text, "toc_title": text}
                if node_ov:
                    override_dict["node_overrides"] = node_ov

            overrides: List[Path] = []
            if override_dict:
                override_file = Path(rec["session_dir"]) / "workbench_override.json"
                override_file.write_text(json.dumps(override_dict, ensure_ascii=False, indent=2), encoding="utf-8")
                overrides.append(override_file)
            return None, base_manifest_path, overrides, notices

        # 情况 2：由工作台自动生成标准 v2 或 v3 manifest（完全无需用户手写 JSON）
        source_cfg: Dict[str, Any] = {"strategy": "docx_document" if is_single_docx else "directory_tree"}
        if is_single_docx:
            source_cfg["file"] = str(effective_source)
            if include_toc and single_headings == 0:
                notices.append("这份单独的 Word 文档未检测到标题样式，已提示你可以取消勾选“包含自动目录”或改用“整份文档作为一章”。")

        cover_cfg: Dict[str, Any] = {
            "header_title": str(cover_input.get("header_title") or ""),
            "sub_title": str(cover_input.get("sub_title") or ""),
            "main_title": str(cover_input.get("main_title") or project_name),
            "author": str(cover_input.get("author") or ""),
            "date": str(cover_input.get("date") or ""),
        }

        if style_preset == "academic":
            if custom_cover:
                cover_cfg["mode"] = "template"
                cover_cfg["template"] = str(custom_cover)
            else:
                cover_cfg["mode"] = "generated"
            manifest: Dict[str, Any] = {
                "schema_version": 3,
                "project_name": project_name,
                "format": {"ref": "preset:academic-basic@1.0.0"},
                "formatting": {
                    "mode": "restyle",
                    "on_unmapped": "preserve",
                    "page_policy": "target",
                },
                "cover": cover_cfg,
                "output": {"documents": documents},
                "source": source_cfg,
            }
        else:
            # v2：official 或 clean
            cover_cfg["template"] = str(custom_cover) if custom_cover else False
            manifest = {
                "schema_version": 2,
                "project_name": project_name,
                "cover": cover_cfg,
                "output": {"documents": documents},
                "source": source_cfg,
            }
            if style_preset == "clean":
                manifest["page_setup"] = dict(CLEAN_PAGE_SETUP)
                manifest["fonts"] = dict(CLEAN_FONTS)

        tree_order = [str(x) for x in (options.get("tree_order") or []) if str(x).strip()]
        ignore_nodes = [str(x) for x in (options.get("ignore_nodes") or []) if str(x).strip()]
        title_overrides = options.get("title_overrides") or {}
        if tree_order and not is_single_docx:
            manifest["tree_order"] = tree_order
        if ignore_nodes and not is_single_docx:
            manifest["ignore_nodes"] = ignore_nodes

        node_ov: Dict[str, Dict[str, str]] = {}
        # 当用户调整了顺序或排除了部分文件时，自动重新顺排未手改的一级标题序号（一、二、三、），
        # 避免排除第 2 项后出现“一、→ 三、”跳号，或把第 2 项上移后出现“二、→ 一、”倒挂。
        if not is_single_docx and effective_source.is_dir() and (tree_order or ignore_nodes):
            raw_tree = scan_directory_to_tree(effective_source)
            ignored_set = set(ignore_nodes)
            included_nodes = [
                n for n in raw_tree
                if (n.get("file") or n.get("folder") or "") not in ignored_set
            ]
            if tree_order:
                order_map = {rel: idx for idx, rel in enumerate(tree_order)}
                included_nodes.sort(key=lambda n: order_map.get(n.get("file") or n.get("folder") or "", 999))
            for seq_idx, node in enumerate(included_nodes, start=1):
                rel_key = node.get("file") or node.get("folder") or ""
                if not rel_key:
                    continue
                if isinstance(title_overrides, dict) and str(title_overrides.get(rel_key) or "").strip():
                    continue
                raw_title = node.get("toc_title") or parse_sort_key_and_title(Path(rel_key).name)[1]
                renumbered = format_node_title(raw_title, 1, seq_idx, "")
                node_ov[rel_key] = {"title": renumbered, "toc_title": raw_title}

        if isinstance(title_overrides, dict) and title_overrides and not is_single_docx:
            for rel_key, new_title in title_overrides.items():
                text = str(new_title or "").strip()
                if text:
                    node_ov[str(rel_key)] = {"title": text, "toc_title": text}
        if node_ov and not is_single_docx:
            manifest["node_overrides"] = node_ov

        return manifest, None, [], notices

    def _materialize_config(
        self,
        rec: Dict[str, Any],
        options: Dict[str, Any],
    ) -> Tuple[Path, Optional[Path], List[Path], List[str], bool, int]:
        effective_source, is_single_docx, single_headings = self._resolve_effective_source(rec, options)
        manifest_dict, existing_manifest, overrides, notices = self._build_manifest_dict(
            rec,
            options,
            effective_source=effective_source,
            is_single_docx=is_single_docx,
            single_headings=single_headings,
        )
        if manifest_dict is not None:
            manifest_file = Path(rec["session_dir"]) / "generated_manifest.json"
            manifest_file.write_text(json.dumps(manifest_dict, ensure_ascii=False, indent=2), encoding="utf-8")
            return effective_source, manifest_file, [], notices, is_single_docx, single_headings
        return effective_source, existing_manifest, overrides, notices, is_single_docx, single_headings

    # ------------------------------------------------------------------
    # 只读预览与材料巡检（相当于 --plan + --intake + --diagnose + 字体检查）
    # ------------------------------------------------------------------

    def inspect_session(self, session_id: str, options: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        rec = self._get_session(session_id)
        opts = dict(options or {})
        use_font_fallbacks = bool(opts.get("use_font_fallbacks", False))

        raw_source = Path(rec["source_path"]).resolve()
        # 1. 原始目录巡检（ZIP / EXIF / 空白页 / 散页图片组）
        intake_summary: Dict[str, Any] = {
            "archives": [],
            "exif_rotated_images": [],
            "blank_images": [],
            "multi_image_folders": [],
            "instructions": [],
        }
        if raw_source.is_dir():
            try:
                intake_summary = inspect_staging_directory(raw_source)
            except Exception:
                pass

        # 2. 扫描全量顶层材料列表（即使某项被用户取消勾选，也在列表里显示便于随时重新勾回！）
        all_top_items: List[Dict[str, Any]] = []
        broken_files: List[Dict[str, str]] = []
        if raw_source.is_dir():
            raw_tree = scan_directory_to_tree(raw_source)
            ignored_set = {str(x) for x in (opts.get("ignore_nodes") or [])}
            title_overrides = opts.get("title_overrides") or {}
            tree_order = [str(x) for x in (opts.get("tree_order") or [])]

            for node in raw_tree:
                rel = node.get("file") or node.get("folder") or ""
                if not rel:
                    continue
                broken_reason = ""
                if node.get("type") == "docx" and node.get("file"):
                    cand = raw_source / node["file"]
                    if cand.is_file() and cand.suffix.lower() == ".docx":
                        if cand.stat().st_size == 0:
                            broken_reason = "0 字节空文件"
                        else:
                            import zipfile
                            if not zipfile.is_zipfile(cand):
                                broken_reason = "损坏或非标准 DOCX"
                if broken_reason:
                    broken_files.append({"rel": rel, "reason": broken_reason})
                all_top_items.append({
                    "rel": rel,
                    "default_title": node.get("title", rel),
                    "title": str(title_overrides.get(rel) or node.get("title", rel)),
                    "type": node.get("type", "folder"),
                    "type_label": _describe_item_type(node.get("type", "folder")),
                    "included": rel not in ignored_set,
                    "child_count": len(node.get("children") or []),
                    "broken": bool(broken_reason),
                    "broken_reason": broken_reason,
                })
            if tree_order:
                order_index = {rel: idx for idx, rel in enumerate(tree_order)}
                all_top_items.sort(key=lambda item: order_index.get(item["rel"], 999))
            # 当用户调整了顺序或排除了条目时，让左侧展示的自动序号与最终顺排目录保持一致
            if tree_order or ignored_set:
                seq_idx = 0
                for item in all_top_items:
                    if not item["included"]:
                        continue
                    seq_idx += 1
                    raw_title = parse_sort_key_and_title(Path(item["rel"]).name)[1]
                    auto_title = format_node_title(raw_title, 1, seq_idx, "")
                    item["default_title"] = auto_title
                    if not str(title_overrides.get(item["rel"]) or "").strip():
                        item["title"] = auto_title

        # 3. 构造标准 manifest 并运行真实 UnifiedSynthesizer.plan()（严格只读）
        effective_source, manifest_path, overrides, notices, is_single_docx, single_headings = self._materialize_config(rec, opts)
        has_base_manifest = bool(rec.get("base_manifest_path"))
        has_docx_content = self._has_docx_content(effective_source)

        plan_data = None
        plan_error = None
        diagnostics_cards: List[Dict[str, Any]] = []
        font_info: Dict[str, Any] = {}
        effective_cover: Dict[str, Any] = {}
        effective_project_name = sanitize_project_name(opts.get("project_name") or rec["default_project_name"])

        with _scoped_build_env(use_font_fallbacks=use_font_fallbacks, allow_draft=False):
            try:
                plan_data = UnifiedSynthesizer.plan(effective_source, manifest_path, override_paths=overrides)
                cfg_dir = effective_source if effective_source.is_dir() else effective_source.parent
                cfg = load_project_config(
                    cfg_dir,
                    manifest_path,
                    project_name=plan_data["project"],
                    override_paths=overrides,
                )
                effective_project_name = cfg.project_name
                effective_cover = {
                    "header_title": str(cfg.cover.get("header_title") or ""),
                    "sub_title": str(cfg.cover.get("sub_title") or ""),
                    "main_title": str(cfg.cover.get("main_title") or cfg.project_name),
                    "author": str(cfg.cover.get("author") or ""),
                    "date": str(cfg.cover.get("date") or ""),
                    "template_name": Path(str(cfg.cover["template"])).name if isinstance(cfg.cover.get("template"), str) and cfg.cover.get("template") else None,
                }
                font_info = _font_fallback_preview(cfg)

                # 源 DOCX 质量诊断（只读）
                diag = analyze_project_sources(effective_source, config=cfg, nodes=plan_data["nodes"])
                for finding in diag.get("findings", []):
                    diagnostics_cards.append(translate_diagnostic_finding(finding))
            except (BuildError, ConfigError, Exception) as exc:
                plan_error = translate_error(exc).to_dict()

        # 4. 转换与权限预警
        conversion_alerts: List[str] = []
        if plan_data:
            if plan_data.get("legacy_doc_count", 0) > 0:
                conversion_alerts.append(
                    f"包含 {plan_data['legacy_doc_count']} 份旧版 .doc 文件，将在临时工作区自动转换（需本机 Word；不会改动原文件）。"
                )
            if plan_data.get("pptx_count", 0) > 0:
                conversion_alerts.append(
                    f"包含 {plan_data['pptx_count']} 份 .pptx 演示文稿，将在临时工作区自动转为 PDF 插入（需本机 PowerPoint，或可先导出同名 PDF）。"
                )

        outline_nodes = []
        if plan_data:
            for node in plan_data.get("nodes", []):
                outline_nodes.append({
                    "level": int(node.get("level") or 1),
                    "title": node.get("title") or "",
                    "type": node.get("type") or "",
                    "type_label": _describe_item_type(node.get("type") or ""),
                    "path": node.get("file") or node.get("folder") or "",
                })

        # 若是单文档 docx_document 模式且 0 标题却勾选了目录，提前在计划阶段就给出友好阻断，
        # 不让用户点生成才撞墙。
        if plan_data is not None and is_single_docx and single_headings == 0:
            wants_toc = any("toc" in (doc.get("parts") or []) for doc in plan_data.get("documents", []))
            if wants_toc:
                plan_error = translate_error("文档未包含各级标题，无法生成目录；请在配置中移除 toc 交付部分或为文档添加标题。").to_dict()

        docs_list = plan_data.get("documents", []) if plan_data else []
        parts_map = plan_data.get("parts", {}) if plan_data else {}

        def _part_is(part_id: str, expected_kind: str) -> bool:
            if part_id == expected_kind or (expected_kind == "generated_toc" and part_id == "toc"):
                return True
            meta = parts_map.get(part_id)
            return isinstance(meta, dict) and meta.get("kind") == expected_kind

        default_include_cover = any(
            _part_is(p, "cover") for d in docs_list for p in (d.get("parts") or [])
        ) if docs_list else True
        default_include_toc = any(
            _part_is(p, "generated_toc") for d in docs_list for p in (d.get("parts") or [])
        ) if docs_list else True
        default_delivery_mode = "split" if len(docs_list) >= 2 else "complete"

        return {
            "session_id": rec["session_id"],
            "origin": rec["origin"],
            "label": rec["label"],
            "source_path": str(raw_source),
            "is_staged_copy": bool(rec["is_staged_copy"]),
            "has_base_manifest": has_base_manifest,
            "strategy": plan_data.get("strategy") if plan_data else ("docx_document" if is_single_docx else "directory_tree"),
            "is_single_docx_candidate": bool(raw_source.is_file() and raw_source.suffix.lower() == ".docx") or (
                raw_source.is_dir() and len(all_top_items) == 1 and all_top_items[0]["type"] == "docx"
            ),
            "is_single_docx_mode": is_single_docx,
            "single_docx_headings": single_headings,
            "has_docx_content": has_docx_content,
            "default_project_name": effective_project_name,
            "default_include_cover": default_include_cover,
            "default_include_toc": default_include_toc,
            "default_delivery_mode": default_delivery_mode,
            "custom_cover_name": Path(rec["custom_cover_path"]).name if rec.get("custom_cover_path") else None,
            "effective_cover": effective_cover,
            "top_items": all_top_items,
            "broken_files": broken_files,
            "outline": outline_nodes,
            "documents": docs_list,
            "counts": {
                "root_count": plan_data.get("root_count", 0) if plan_data else 0,
                "node_count": plan_data.get("node_count", 0) if plan_data else 0,
                "heading_count": plan_data.get("heading_count", 0) if plan_data else 0,
                "legacy_doc_count": plan_data.get("legacy_doc_count", 0) if plan_data else 0,
                "pptx_count": plan_data.get("pptx_count", 0) if plan_data else 0,
            },
            "warnings": (plan_data.get("warnings", []) if plan_data else []) + notices,
            "conversion_alerts": conversion_alerts,
            "intake": {
                "archives": intake_summary.get("archives", []),
                "exif_rotated_count": len(intake_summary.get("exif_rotated_images", [])),
                "blank_images": intake_summary.get("blank_images", []),
                "multi_image_folders": intake_summary.get("multi_image_folders", []),
            },
            "diagnostics": diagnostics_cards,
            "fonts": font_info,
            "plan_error": plan_error,
            "can_build": plan_data is not None and plan_error is None,
            "manifest_ready": manifest_path is not None and manifest_path.is_file(),
        }

    # ------------------------------------------------------------------
    # 异步构建 + 自动 smoke_test 核验
    # ------------------------------------------------------------------

    def start_build(self, session_id: str, options: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        rec = self._get_session(session_id)
        opts = dict(options or {})
        job_id = uuid.uuid4().hex[:12]

        # 确定安全的输出目录（默认落在会话隔离 output/<项目名>）
        custom_out = str(opts.get("output_dir") or "").strip()
        project_name = sanitize_project_name(opts.get("project_name") or rec["default_project_name"])
        if custom_out:
            output_dir = Path(custom_out).expanduser().resolve()
        else:
            output_dir = (Path(rec["session_dir"]) / "output" / project_name).resolve()

        job: Dict[str, Any] = {
            "job_id": job_id,
            "session_id": session_id,
            "status": "queued",  # queued | running | succeeded | failed
            "stage": "preparing",
            "stage_label": "正在准备材料与核对配置...",
            "progress": 10,
            "started_at": time.time(),
            "finished_at": None,
            "output_dir": str(output_dir),
            "fidelity": None,
            "deliveries": [],
            "verdict": None,
            "error": None,
            "logs": "",
            "cli_equivalent": [],
        }
        with self._lock:
            self._jobs[job_id] = job

        worker = threading.Thread(
            target=self._run_build_job,
            args=(job_id, rec, opts, output_dir),
            daemon=True,
        )
        worker.start()
        return self.get_job(job_id)

    def _update_job(self, job_id: str, **updates: Any) -> None:
        with self._lock:
            if job_id in self._jobs:
                self._jobs[job_id].update(updates)

    def _run_build_job(
        self,
        job_id: str,
        rec: Dict[str, Any],
        opts: Dict[str, Any],
        output_dir: Path,
    ) -> None:
        import smoke_test

        use_font_fallbacks = bool(opts.get("use_font_fallbacks", False))
        allow_draft = bool(opts.get("allow_draft", False))
        updatable_toc = bool(opts.get("updatable_toc", False))

        log_buffer = io.StringIO()
        try:
            with self._build_lock:
                self._update_job(
                    job_id,
                    status="running",
                    stage="preparing",
                    stage_label="第 1 步 / 共 4 步：核对材料与配置契约...",
                    progress=15,
                )
                effective_source, manifest_path, overrides, _notices, _single, _headings = self._materialize_config(rec, opts)

                # 先检查当前后端真实能力（不盲目假设精确或草稿）
                env_info = self.get_environment(refresh=False)
                exact_ready = bool(env_info["office"]["exact_ready"])
                effective_allow_draft = allow_draft and not exact_ready

                if not exact_ready and not effective_allow_draft:
                    raise BuildError(env_info["office"]["reason"] or "未检测到可用的 Microsoft Word。")

                # 记录等价 CLI 命令（透明桥接高级用户）
                cmd_flags = ["--source", str(effective_source)]
                if manifest_path:
                    cmd_flags += ["--manifest", str(manifest_path)]
                for ov in overrides:
                    cmd_flags += ["--override", str(ov)]
                cmd_flags += ["--output-dir", str(output_dir)]
                if use_font_fallbacks:
                    cmd_flags.append("--font-fallbacks")
                if updatable_toc and not effective_allow_draft:
                    cmd_flags.append("--updatable-toc")
                if effective_allow_draft:
                    cmd_flags.append("--allow-draft")
                cli_commands = [
                    "python3 synthesize.py " + " ".join(cmd_flags),
                    "python3 smoke_test.py " + " ".join(cmd_flags),
                ]
                self._update_job(job_id, cli_equivalent=cli_commands)

                with _scoped_build_env(
                    use_font_fallbacks=use_font_fallbacks,
                    allow_draft=effective_allow_draft,
                    updatable_toc=updatable_toc and not effective_allow_draft,
                ):
                    actual_fidelity = build_fidelity()
                    is_draft = actual_fidelity == "draft"
                    self._update_job(
                        job_id,
                        fidelity=actual_fidelity,
                        stage="building",
                        stage_label=(
                            "第 2 步 / 共 4 步：正在合并材料并生成草稿（不修改原文件）..."
                            if is_draft
                            else "第 2 步 / 共 4 步：正在排版正文并调用本机 Microsoft Word 核对真实页码与版式..."
                        ),
                        progress=45,
                    )

                    # 运行真实引擎构建
                    with contextlib.redirect_stdout(log_buffer):
                        published = UnifiedSynthesizer.synthesize(
                            effective_source,
                            output_dir=output_dir,
                            manifest_path=manifest_path,
                            override_paths=overrides,
                            keep_work=False,
                        )
                        plan = UnifiedSynthesizer.plan(
                            effective_source,
                            manifest_path=manifest_path,
                            override_paths=overrides,
                        )

                    self._update_job(
                        job_id,
                        stage="verifying",
                        stage_label=(
                            "第 3 步 / 共 4 步：正在自动运行交付结构与内容完整度核验..."
                            if is_draft
                            else "第 3 步 / 共 4 步：正在自动运行完整交付核验（复核文字、书签与 Word 页码）..."
                        ),
                        progress=80,
                    )

                    smoke_buf = io.StringIO()
                    with contextlib.redirect_stdout(smoke_buf):
                        smoke_ok = smoke_test.test_project(
                            effective_source,
                            output_dir=output_dir,
                            manifest_path=manifest_path,
                            override_paths=overrides,
                            structure_only=is_draft,
                            draft=is_draft,
                        )
                    smoke_output = smoke_buf.getvalue()
                    log_buffer.write("\n--- 自动交付核验（smoke_test） ---\n")
                    log_buffer.write(smoke_output)

                # 整理交付物清单
                deliveries = []
                has_cross_file_toc = False
                for spec in plan.get("documents", []):
                    doc_id = spec["id"]
                    toc_cfg = spec.get("toc") or {}
                    if toc_cfg and toc_cfg.get("reference") != doc_id:
                        has_cross_file_toc = True
                    target = published.get(doc_id)
                    if target is None:
                        expected_name = draft_filename(spec["filename"]) if is_draft else spec["filename"]
                        candidate = output_dir / expected_name
                        target = candidate if candidate.is_file() else None
                    if target is not None and Path(target).is_file():
                        tpath = Path(target).resolve()
                        deliveries.append({
                            "id": doc_id,
                            "filename": tpath.name,
                            "abs_path": str(tpath),
                            "size_bytes": tpath.stat().st_size,
                            "parts": list(spec.get("parts") or []),
                            "download_url": f"/api/jobs/{job_id}/download/{doc_id}",
                        })

                # 提取字体记录
                font_record = None
                meta_name = DRAFT_METADATA_NAME if is_draft else "build-metadata.json"
                meta_path = output_dir / meta_name
                if meta_path.is_file():
                    try:
                        font_record = json.loads(meta_path.read_text(encoding="utf-8")).get("fonts")
                    except Exception:
                        font_record = None
                if font_record is None and plan.get("fonts"):
                    font_record = {
                        "substitutions": plan["fonts"].get("substitutions", []),
                        "missing_unreplaced": [
                            f["name"] for f in plan["fonts"].get("fonts", []) if f.get("status") == MISSING
                        ],
                    }

                smoke_last_line = next(
                    (line.strip() for line in reversed(smoke_output.splitlines()) if line.strip()),
                    "",
                )
                verdict = build_delivery_verdict(
                    fidelity=actual_fidelity,
                    smoke_passed=bool(smoke_ok),
                    smoke_message=smoke_last_line,
                    font_record=font_record,
                    has_cross_file_toc=has_cross_file_toc,
                    body_paragraphs_checked=_extract_smoke_paragraph_count(smoke_output),
                )

                self._update_job(
                    job_id,
                    status="succeeded" if smoke_ok else "failed",
                    stage="done" if smoke_ok else "verify_failed",
                    stage_label="全部完成并已通过自动核验！" if smoke_ok else "文档已生成，但自动核验未通过",
                    progress=100,
                    finished_at=time.time(),
                    deliveries=deliveries,
                    verdict=verdict,
                    error=None if smoke_ok else translate_error(smoke_last_line or "交付核验未通过").to_dict(),
                    logs=log_buffer.getvalue(),
                )
        except Exception as exc:
            friendly = translate_error(exc)
            log_buffer.write(f"\n[错误] {type(exc).__name__}: {exc}\n")
            self._update_job(
                job_id,
                status="failed",
                stage="failed",
                stage_label="构建未完成（原文件与旧版成果均未改动）",
                progress=100,
                finished_at=time.time(),
                error=friendly.to_dict(),
                logs=log_buffer.getvalue(),
            )

    def get_job(self, job_id: str) -> Dict[str, Any]:
        with self._lock:
            job = self._jobs.get(job_id)
            if job is None:
                raise KeyError("找不到对应的构建任务。")
            return copy.deepcopy(job)

    def resolve_download_path(self, job_id: str, doc_id: str) -> Path:
        job = self.get_job(job_id)
        for item in job.get("deliveries", []):
            if item["id"] == doc_id:
                path = Path(item["abs_path"]).resolve()
                out_dir = Path(job["output_dir"]).resolve()
                if path.is_file() and path.is_relative_to(out_dir):
                    return path
        raise FileNotFoundError("找不到对应的交付文件。")

    def resolve_session_manifest(self, session_id: str) -> Path:
        rec = self._get_session(session_id)
        generated = Path(rec["session_dir"]) / "generated_manifest.json"
        if generated.is_file():
            return generated.resolve()
        if rec.get("base_manifest_path") and Path(rec["base_manifest_path"]).is_file():
            return Path(rec["base_manifest_path"]).resolve()
        raise FileNotFoundError("当前工作区尚未生成配置清单。")

    # ------------------------------------------------------------------
    # 本机桌面便利操作（打开文件夹 / 原生目录选择器）
    # ------------------------------------------------------------------

    def reveal_path(self, target_path: str) -> Dict[str, Any]:
        """在系统文件管理器（访达 / 资源管理器）中打开目标目录或文件。"""
        path = Path(target_path).expanduser().resolve()
        if not path.exists():
            raise FileNotFoundError("找不到要打开的文件夹。")
        # 安全限制：只允许打开工作台或输出目录下的结果路径，避免任意执行外部文件
        allowed_roots = [self.work_root.resolve(), (self.repo_root / "output").resolve()]
        with self._lock:
            for job in self._jobs.values():
                if job.get("output_dir"):
                    allowed_roots.append(Path(job["output_dir"]).resolve())
        if not any(path == root or path.is_relative_to(root) for root in allowed_roots):
            raise PermissionError("出于安全限制，仅允许打开本次生成的结果目录。")

        folder = path if path.is_dir() else path.parent
        system = platform.system()
        if system == "Darwin":
            subprocess.Popen(["open", str(folder)])
        elif system == "Windows":
            os.startfile(str(folder))  # type: ignore[attr-defined]
        else:
            subprocess.Popen(["xdg-open", str(folder)])
        return {"opened": str(folder)}

    def pick_local_folder(self) -> Dict[str, Any]:
        """在独立短生命周期子进程中调起系统原生文件夹选择框（不阻塞主线程）。"""
        helper = (
            "import tkinter as tk\n"
            "from tkinter import filedialog\n"
            "root = tk.Tk()\n"
            "root.withdraw()\n"
            "try:\n"
            "    root.attributes('-topmost', True)\n"
            "except Exception:\n"
            "    pass\n"
            "path = filedialog.askdirectory(title='选择要合并的材料文件夹')\n"
            "root.destroy()\n"
            "print(path or '')\n"
        )
        try:
            proc = subprocess.run(
                [sys.executable, "-c", helper],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=120,
            )
        except Exception as exc:
            return {"available": False, "path": "", "reason": f"无法打开系统文件夹选择框: {exc}"}
        if proc.returncode != 0:
            return {"available": False, "path": "", "reason": "当前环境不支持图形文件夹选择框，请直接拖拽文件夹到页面。"}
        chosen = (proc.stdout or "").strip()
        return {"available": True, "path": chosen, "cancelled": not bool(chosen)}
