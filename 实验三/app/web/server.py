# -*- coding: utf-8 -*-
"""单文件 HTTP 入口：标准库实现，无第三方依赖。

运行：
    python -m app.web.server              # http://127.0.0.1:8765
    python -m app.web.server --reset      # 重建演示数据
"""
from __future__ import annotations

import argparse
import json
import mimetypes
import os
import traceback
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

from ..application.agent import AgentService
from ..application.library import LibraryService
from ..domain.model import DomainError
from ..infrastructure.db import init_db

BASE_DIR = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
STATIC_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static")

library = LibraryService()
agent = AgentService(library)


class Handler(BaseHTTPRequestHandler):
    server_version = "QianmoLibrary/3.0"

    def log_message(self, fmt, *args):
        print("[web] " + (fmt % args))

    # ------------------------------------------------------------ utility
    def _json(self, payload, status=200):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _body(self) -> dict:
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            return {}
        raw = self.rfile.read(length)
        try:
            return json.loads(raw.decode("utf-8"))
        except json.JSONDecodeError:
            raise ValueError("请求体不是合法 JSON")

    def _static(self, path: str):
        rel = path.lstrip("/") or "index.html"
        full = os.path.abspath(os.path.join(STATIC_DIR, rel))
        if not full.startswith(os.path.abspath(STATIC_DIR)):
            self._json({"error": "forbidden"}, 403)
            return
        if not os.path.exists(full) or os.path.isdir(full):
            self._json({"error": "not found"}, 404)
            return
        ctype, _ = mimetypes.guess_type(full)
        ctype = ctype or "application/octet-stream"
        if ctype.startswith("text/") or ctype in ("application/javascript", "application/json"):
            ctype += "; charset=utf-8"
        with open(full, "rb") as fh:
            body = fh.read()
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-cache")
        self.end_headers()
        self.wfile.write(body)

    # ------------------------------------------------------------ routes
    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        q = {k: v[0] for k, v in parse_qs(parsed.query).items()}
        try:
            if path == "/api/health":
                self._json({"ok": True, "service": "qianmo-library", "version": "3.0"})
            elif path == "/api/bootstrap":
                reader_id = q.get("reader", "R001")
                account = library.account(reader_id)
                self._json({
                    "account": account,
                    "loans": library.loans(reader_id),
                    "reservations": library.reservations(reader_id),
                    "catalog": library.catalog(),
                    "categories": library.categories(),
                    "sessionId": "S" + uuid.uuid4().hex[:10].upper(),
                })
            elif path == "/api/catalog":
                self._json({"items": library.catalog(q.get("q", ""), q.get("category", ""))})
            elif path == "/api/loans":
                self._json({"items": library.loans(q.get("reader", "R001"))})
            elif path == "/api/account":
                self._json(library.account(q.get("reader", "R001")))
            elif path == "/api/dashboard":
                self._json(library.dashboard())
            elif path == "/api/audit":
                self._json({"items": library.dashboard()["recentAudit"]})
            elif path == "/" or path == "":
                self._static("index.html")
            elif path == "/ops":
                self._static("ops.html")
            else:
                self._static(path)
        except DomainError as exc:
            self._json({"code": exc.code.value, "message": exc.message}, 409)
        except Exception:
            traceback.print_exc()
            self._json({"error": "internal_error"}, 500)

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            body = self._body()
            if path == "/api/renew":
                result = library.renew(
                    body.get("readerId", "R001"),
                    body.get("barcode", ""),
                    body.get("idempotencyKey") or "ui:" + uuid.uuid4().hex,
                )
                self._json(result)
            elif path == "/api/reserve":
                result = library.reserve(
                    body.get("readerId", "R001"),
                    body.get("isbn", ""),
                    body.get("idempotencyKey") or "ui:" + uuid.uuid4().hex,
                )
                self._json(result)
            elif path == "/api/agent/message":
                result = agent.message(
                    body.get("readerId", "R001"),
                    body.get("sessionId") or "S" + uuid.uuid4().hex[:10].upper(),
                    body.get("text", ""),
                )
                self._json(result)
            elif path == "/api/reset":
                # 仅用于本地演示；生产环境应删除此路由
                init_db(reset=True)
                self._json({"ok": True})
            else:
                self._json({"error": "not found"}, 404)
        except DomainError as exc:
            self._json({"code": exc.code.value, "message": exc.message}, 409)
        except ValueError as exc:
            self._json({"error": str(exc)}, 400)
        except Exception:
            traceback.print_exc()
            self._json({"error": "internal_error"}, 500)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--reset", action="store_true")
    args = parser.parse_args()
    init_db(reset=args.reset)
    httpd = ThreadingHTTPServer((args.host, args.port), Handler)
    print("阡陌图书馆原型已启动：http://%s:%d" % (args.host, args.port))
    print("读者端 /   馆员端 /ops   演示数据重置：--reset")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止")


if __name__ == "__main__":
    main()
