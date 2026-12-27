# -*- coding: utf-8 -*-
"""本地图形工作台 HTTP 服务器（仅用 Python 标准库，仅监听 127.0.0.1）。

安全措施：
- 仅绑定回环地址 ``127.0.0.1``，绝不暴露到局域网；
- 校验 ``Host`` 头只允许 ``127.0.0.1`` / ``localhost``（防 DNS Rebinding）；
- 所有写操作 POST 接口强制校验随机生成的 ``X-Workbench-Token``（防跨站请求伪造）；
- 文件下载与打开文件夹受限于本次工作台/任务允许目录内。
"""

from __future__ import annotations

import base64
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
from pathlib import Path
import secrets
import socket
import threading
import urllib.parse
import webbrowser
from typing import Any, Dict, Optional, Tuple

from .user_messages import translate_error
from .workbench import WorkbenchService

ASSETS_DIR = Path(__file__).resolve().parent / "ui_assets"
INDEX_HTML_PATH = ASSETS_DIR / "index.html"
MAX_UPLOAD_BYTES = 300 * 1024 * 1024  # 单文件上限 300 MB，防止意外内存爆掉


def _is_allowed_host(host_header: str) -> bool:
    if not host_header:
        return True
    host = host_header.split(":", 1)[0].strip().lower()
    return host in ("127.0.0.1", "localhost", "[::1]")


def _choose_port(preferred: int = 8765) -> int:
    if preferred > 0:
        return preferred
    for candidate in range(8765, 8785):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                sock.bind(("127.0.0.1", candidate))
                return candidate
            except OSError:
                continue
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


class WorkbenchHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = True
    daemon_threads = True

    def __init__(
        self,
        server_address: Tuple[str, int],
        service: WorkbenchService,
        token: str,
    ) -> None:
        self.service = service
        self.token = token
        super().__init__(server_address, WorkbenchRequestHandler)


class WorkbenchRequestHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, format: str, *args: Any) -> None:
        # 保持终端输出干净友好，不刷屏原始 HTTP 访问日志
        pass

    @property
    def wb_server(self) -> WorkbenchHTTPServer:
        return self.server  # type: ignore[return-value]

    def _check_host(self) -> bool:
        if not _is_allowed_host(self.headers.get("Host", "")):
            self._send_json({"error": {"title": "拒绝访问", "summary": "仅允许从本机访问工作台。"}}, status=HTTPStatus.FORBIDDEN)
            return False
        return True

    def _check_token(self) -> bool:
        provided = self.headers.get("X-Workbench-Token", "")
        if not provided or not secrets.compare_digest(provided, self.wb_server.token):
            self._send_json(
                {"error": {"title": "会话校验失败", "summary": "请刷新页面后重试。"}},
                status=HTTPStatus.FORBIDDEN,
            )
            return False
        return True

    def _read_body(self) -> bytes:
        length_str = self.headers.get("Content-Length", "0")
        try:
            length = int(length_str)
        except ValueError:
            raise ValueError("请求体长度无效。")
        if length < 0 or length > MAX_UPLOAD_BYTES:
            raise ValueError(f"单个文件大小超出上限（最大支持 {MAX_UPLOAD_BYTES // (1024 * 1024)} MB）。")
        return self.rfile.read(length) if length > 0 else b""

    def _read_json(self) -> Dict[str, Any]:
        raw = self._read_body()
        if not raw:
            return {}
        data = json.loads(raw.decode("utf-8"))
        if not isinstance(data, dict):
            raise ValueError("请求数据格式应为 JSON 对象。")
        return data

    def _send_bytes(
        self,
        body: bytes,
        *,
        content_type: str,
        status: int = HTTPStatus.OK,
        extra_headers: Optional[Dict[str, str]] = None,
    ) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _send_json(self, payload: Any, *, status: int = HTTPStatus.OK) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self._send_bytes(body, content_type="application/json; charset=utf-8", status=status)

    def _send_file(self, path: Path, download_name: Optional[str] = None) -> None:
        data = path.read_bytes()
        name = download_name or path.name
        quoted = urllib.parse.quote(name)
        suffix = path.suffix.lower()
        ctype = (
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            if suffix == ".docx"
            else "application/json; charset=utf-8"
            if suffix == ".json"
            else "application/octet-stream"
        )
        self._send_bytes(
            data,
            content_type=ctype,
            extra_headers={
                "Content-Disposition": f"attachment; filename*=UTF-8''{quoted}",
            },
        )

    def _send_friendly_error(self, exc: Exception, status: int = HTTPStatus.BAD_REQUEST) -> None:
        self._send_json({"ok": False, "error": translate_error(exc).to_dict()}, status=status)

    # ------------------------------------------------------------------
    # GET 路由
    # ------------------------------------------------------------------

    def do_GET(self) -> None:
        if not self._check_host():
            return
        parsed = urllib.parse.urlsplit(self.path)
        path = parsed.path
        query = urllib.parse.parse_qs(parsed.query)

        try:
            if path in ("/", "/index.html"):
                html_text = INDEX_HTML_PATH.read_text(encoding="utf-8")
                rendered = html_text.replace("__WORKBENCH_TOKEN__", self.wb_server.token)
                self._send_bytes(
                    rendered.encode("utf-8"),
                    content_type="text/html; charset=utf-8",
                    extra_headers={
                        "Content-Security-Policy": (
                            "default-src 'self'; "
                            "script-src 'self' 'unsafe-inline'; "
                            "style-src 'self' 'unsafe-inline'; "
                            "img-src 'self' data:; "
                            "connect-src 'self'; "
                            "frame-ancestors 'none'"
                        ),
                    },
                )
                return

            if path == "/api/health":
                self._send_json({"ok": True})
                return

            if path == "/api/environment":
                refresh = query.get("refresh", ["0"])[0] in ("1", "true", "yes")
                self._send_json(self.wb_server.service.get_environment(refresh=refresh))
                return

            if path == "/api/sources":
                from .workbench import list_available_sources
                self._send_json(list_available_sources(self.wb_server.service.repo_root))
                return

            parts = [p for p in path.split("/") if p]
            # GET /api/jobs/<job_id>
            if len(parts) == 3 and parts[0] == "api" and parts[1] == "jobs":
                self._send_json(self.wb_server.service.get_job(parts[2]))
                return

            # GET /api/jobs/<job_id>/download/<doc_id>
            if len(parts) == 5 and parts[0] == "api" and parts[1] == "jobs" and parts[3] == "download":
                file_path = self.wb_server.service.resolve_download_path(parts[2], parts[4])
                self._send_file(file_path)
                return

            # GET /api/sessions/<sid>/manifest
            if len(parts) == 4 and parts[0] == "api" and parts[1] == "sessions" and parts[3] == "manifest":
                m_path = self.wb_server.service.resolve_session_manifest(parts[2])
                self._send_file(m_path, download_name="manifest.json")
                return

            self._send_json({"error": {"title": "接口不存在", "summary": f"未找到路径 {path}"}}, status=HTTPStatus.NOT_FOUND)
        except KeyError as exc:
            self._send_friendly_error(exc, status=HTTPStatus.NOT_FOUND)
        except FileNotFoundError as exc:
            self._send_friendly_error(exc, status=HTTPStatus.NOT_FOUND)
        except Exception as exc:
            self._send_friendly_error(exc, status=HTTPStatus.INTERNAL_SERVER_ERROR)

    # ------------------------------------------------------------------
    # POST 路由（全部需 Token 校验）
    # ------------------------------------------------------------------

    def do_POST(self) -> None:
        if not self._check_host() or not self._check_token():
            return
        parsed = urllib.parse.urlsplit(self.path)
        path = parsed.path
        parts = [p for p in path.split("/") if p]

        try:
            svc = self.wb_server.service

            if path == "/api/pick-folder":
                self._send_json(svc.pick_local_folder())
                return

            if path == "/api/reveal":
                data = self._read_json()
                self._send_json(svc.reveal_path(str(data.get("path") or "")))
                return

            if path == "/api/sessions/demo":
                data = self._read_json()
                result = svc.create_session_from_demo(str(data.get("demo_id") or ""))
                self._send_json(result)
                return

            if path == "/api/sessions/local":
                data = self._read_json()
                result = svc.create_session_from_local_path(
                    str(data.get("path") or ""),
                    manifest_path=data.get("manifest_path"),
                )
                self._send_json(result)
                return

            if path == "/api/sessions/upload-init":
                data = self._read_json()
                result = svc.init_upload_session(
                    label=data.get("label"),
                    session_id=data.get("session_id"),
                )
                self._send_json(result)
                return

            if path == "/api/sessions/upload":
                data = self._read_json()
                raw_files = data.get("files") or []
                decoded = []
                for item in raw_files:
                    rel = str(item.get("path") or item.get("name") or "")
                    b64 = str(item.get("content_base64") or "")
                    decoded.append((rel, base64.b64decode(b64)))
                result = svc.create_session_from_uploads(
                    decoded,
                    label=data.get("label"),
                    session_id=data.get("session_id"),
                )
                self._send_json(result)
                return

            if len(parts) == 4 and parts[0] == "api" and parts[1] == "sessions":
                sid, action = parts[2], parts[3]

                if action == "upload-file":
                    rel_encoded = self.headers.get("X-File-Path", "")
                    rel_path = urllib.parse.unquote(rel_encoded)
                    payload = self._read_body()
                    self._send_json(svc.add_uploaded_file(sid, rel_path, payload))
                    return

                if action == "upload-finalize":
                    data = self._read_json()
                    self._send_json(svc.finalize_upload_session(sid, label=data.get("label")))
                    return

                if action == "cover-template":
                    name_encoded = self.headers.get("X-File-Name", "cover.docx")
                    fname = urllib.parse.unquote(name_encoded)
                    payload = self._read_body()
                    self._send_json(svc.upload_cover_template(sid, fname, payload))
                    return

                if action == "clear-cover-template":
                    self._send_json(svc.clear_cover_template(sid))
                    return

                if action == "unpack-zips":
                    res = svc.unpack_zips(sid)
                    data = self._read_json()
                    res["session"] = svc.inspect_session(sid, options=data.get("options"))
                    self._send_json(res)
                    return

                if action == "merge-images":
                    data = self._read_json()
                    res = svc.merge_folder_images(sid, str(data.get("folder") or ""))
                    res["session"] = svc.inspect_session(sid, options=data.get("options"))
                    self._send_json(res)
                    return

                if action == "inspect":
                    data = self._read_json()
                    self._send_json(svc.inspect_session(sid, options=data.get("options")))
                    return

                if action == "build":
                    data = self._read_json()
                    self._send_json(svc.start_build(sid, options=data.get("options")))
                    return

            self._send_json({"error": {"title": "接口不存在", "summary": f"未找到路径 {path}"}}, status=HTTPStatus.NOT_FOUND)
        except KeyError as exc:
            self._send_friendly_error(exc, status=HTTPStatus.NOT_FOUND)
        except PermissionError as exc:
            self._send_friendly_error(exc, status=HTTPStatus.FORBIDDEN)
        except ValueError as exc:
            self._send_friendly_error(exc, status=HTTPStatus.BAD_REQUEST)
        except Exception as exc:
            self._send_friendly_error(exc, status=HTTPStatus.INTERNAL_SERVER_ERROR)


def create_server(
    *,
    port: int = 0,
    service: Optional[WorkbenchService] = None,
    token: Optional[str] = None,
) -> Tuple[WorkbenchHTTPServer, str]:
    """创建本地工作台服务器但不阻塞，便于单元测试和主进程启动复用。"""
    actual_port = _choose_port(port)
    svc = service or WorkbenchService()
    csrf_token = token or secrets.token_hex(24)
    server = WorkbenchHTTPServer(("127.0.0.1", actual_port), svc, csrf_token)
    url = f"http://127.0.0.1:{server.server_address[1]}"
    return server, url


def run_workbench_server(*, port: int = 0, open_browser: bool = True) -> int:
    """启动图形工作台并在终端打印清晰的中文使用说明。"""
    try:
        server, url = create_server(port=port)
    except OSError as exc:
        print(f"\n[提示] 无法在指定端口启动本地工作台（可能端口 {port} 已被占用）: {exc}")
        print("[下一步建议] 请关闭已经打开的“公文材料合成助手”窗口，或不加 --port 让程序自动选择空闲端口。\n")
        return 1
    print("\n" + "=" * 65)
    print("  公文材料合成助手 · 本地图形工作台已启动")
    print("=" * 65)
    print(f"  请在浏览器中打开: {url}")
    print("  说明: 本服务仅运行在你的本机（127.0.0.1），不会上传任何材料到网络。")
    print("  提示: 合并完成后，按 Ctrl+C 或直接关闭本窗口即可退出。")
    print("=" * 65 + "\n", flush=True)

    if open_browser:
        threading.Timer(0.4, lambda: webbrowser.open(url)).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n正在关闭公文材料合成助手...")
    finally:
        server.server_close()
    return 0
