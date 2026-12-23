# -*- coding: utf-8 -*-
"""独立网页版：本地 HTTP 服务 + 拖拽上传页面。

只依赖 Python 标准库。启动后浏览器打开 http://127.0.0.1:8765 ，
把 PDF 拖进页面即可转换并下载可编辑 PPTX。转换参数由 engine.py 固定。

API:
  GET  /                        -> 上传页面 index.html
  POST /api/convert  (multipart) -> 返回 task_id，后台异步转换
  GET  /api/status?task=...     -> 进度/状态
  GET  /api/download?task=...   -> 下载 pptx
"""

from __future__ import annotations

import os
import sys
import json
import uuid
import threading
import tempfile
import urllib.parse
import webbrowser
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from email.parser import BytesParser
from email import policy

from engine import convert_one, default_output

HERE = os.path.dirname(os.path.abspath(__file__))
INDEX = os.path.join(HERE, "web", "index.html")

TASKS: dict[str, dict] = {}
TASKS_LOCK = threading.Lock()
WORK_DIR = tempfile.mkdtemp(prefix="pdf2ppt_web_")
PORT = 8765


def _set(task_id, **kw):
    with TASKS_LOCK:
        TASKS.setdefault(task_id, {}).update(kw)


def _run_convert(task_id, pdf_path, out_path):
    def progress(cur, total, msg):
        _set(task_id, progress=int(cur / total * 100) if total else 0, message=msg)
    try:
        _set(task_id, state="running", progress=1, message="正在转换…")
        convert_one(pdf_path, out_path, progress=progress)
        _set(task_id, state="done", progress=100, message="完成",
             download_name=os.path.basename(out_path))
    except Exception as exc:
        import traceback
        traceback.print_exc()
        _set(task_id, state="error", message=str(exc))


def _parse_multipart(body: bytes, content_type: str):
    """用 email 标准库解析 multipart，返回 {field: (filename, bytes)}。"""
    fake = ("Content-Type: " + content_type + "\r\n"
            "MIME-Version: 1.0\r\n\r\n").encode("utf-8") + body
    msg = BytesParser(policy=policy.default).parsebytes(fake)
    if not msg.is_multipart():
        return {}
    result = {}
    for part in msg.iter_parts():
        name = part.get_param("name", header="content-disposition")
        if not name:
            continue
        filename = part.get_filename()
        data = part.get_payload(decode=True) or b""
        result[name] = (filename, data)
    return result


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass  # 保持控制台干净

    def _send(self, code, body: bytes, ctype="text/html; charset=utf-8", extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"),
                   "application/json; charset=utf-8")

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)

        if path in ("/", "/index.html"):
            try:
                with open(INDEX, "rb") as f:
                    self._send(200, f.read())
            except FileNotFoundError:
                self._send(500, "缺少 index.html".encode("utf-8"))
            return

        if path == "/api/status":
            tid = (qs.get("task") or [""])[0]
            with TASKS_LOCK:
                info = dict(TASKS.get(tid, {"state": "unknown", "message": "未知任务"}))
            self._json(info)
            return

        if path == "/api/download":
            tid = (qs.get("task") or [""])[0]
            with TASKS_LOCK:
                info = dict(TASKS.get(tid, {}))
            fpath = info.get("out_path")
            if not fpath or not os.path.isfile(fpath):
                self._send(404, "文件不存在".encode("utf-8"))
                return
            with open(fpath, "rb") as f:
                data = f.read()
            name = info.get("download_name") or "result.pptx"
            quoted = urllib.parse.quote(name)
            self._send(200, data,
                       "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                       {"Content-Disposition": f"attachment; filename*=UTF-8''{quoted}"})
            return

        self._send(404, "Not Found".encode("utf-8"))

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path != "/api/convert":
            self._send(404, "Not Found".encode("utf-8"))
            return
        length = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(length)
        ctype = self.headers.get("Content-Type", "")
        try:
            parts = _parse_multipart(body, ctype)
            entry = parts.get("file")
            if not entry:
                self._json({"error": "没有收到文件"}, 400)
                return
            filename, data = entry
            if not filename or not filename.lower().endswith(".pdf"):
                self._json({"error": "请上传 PDF 文件"}, 400)
                return
            tid = uuid.uuid4().hex
            safe = os.path.basename(filename)
            pdf_path = os.path.join(WORK_DIR, tid + "_" + safe)
            with open(pdf_path, "wb") as f:
                f.write(data)
            out_path = os.path.splitext(pdf_path)[0] + ".pptx"
            _set(tid, state="queued", progress=0, message="排队中…",
                 out_path=out_path, download_name=os.path.splitext(safe)[0] + ".pptx")
            threading.Thread(target=_run_convert, args=(tid, pdf_path, out_path),
                             daemon=True).start()
            self._json({"task_id": tid})
        except Exception as exc:
            import traceback
            traceback.print_exc()
            self._json({"error": str(exc)}, 500)


def main():
    srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    url = f"http://127.0.0.1:{PORT}/"
    print(f"网页版已启动：{url}")
    print("把 PDF 拖进页面即可转换。关闭此窗口即停止服务。")
    try:
        webbrowser.open(url)
    except Exception:
        pass
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()


if __name__ == "__main__":
    main()
