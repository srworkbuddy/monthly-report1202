#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""智慧零售交付月报看板 · 本地服务
静态服务 + POST /api/save（将后台修改直接写入 data.js，实现正式看板实时同步）
用法：python3 server.py  （或双击「启动看板.command」）
"""
import json
import os
import sys
import webbrowser
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

PORT = 8737
ROOT = os.path.dirname(os.path.abspath(__file__))


class DashHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=ROOT, **kwargs)

    def _cors(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")

    def do_OPTIONS(self):
        self.send_response(204)
        self._cors()
        self.end_headers()

    def do_GET(self):
        """data.js 版本探针：看板轮询此接口，保存后自动刷新"""
        path = self.path.split("?")[0]
        if path == "/api/mtime":
            try:
                mt = str(os.path.getmtime(os.path.join(ROOT, "data.js")))
            except Exception:
                mt = "0"
            body = json.dumps({"mtime": mt}).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self._cors()
            self.end_headers()
            self.wfile.write(body)
            return
        if path == "/api/ping":
            body = b'{"ok":true}'
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self._cors()
            self.end_headers()
            self.wfile.write(body)
            return
        super().do_GET()

    def end_headers(self):
        """data.js / index.html 不缓存，保存后刷新立即生效"""
        try:
            p = self.path.split("?")[0]
            if p.endswith((".js", ".html")) and not p.startswith("/api/"):
                self.send_header("Cache-Control", "no-cache")
        except Exception:
            pass
        super().end_headers()

    def do_POST(self):
        path = self.path.split("?")[0]
        if path == "/api/import":
            """导入新版 PPT：请求体为 pptx 原始字节，解析合并写入 data.js，正式看板自动刷新"""
            try:
                import tempfile
                length = int(self.headers.get("Content-Length") or 0)
                body = self.rfile.read(length)
                if not body or length < 1000:
                    raise ValueError("未收到有效的 PPT 文件")
                fd, tmp = tempfile.mkstemp(suffix=".pptx")
                with os.fdopen(fd, "wb") as f:
                    f.write(body)
                try:
                    from importer import run_import
                    rpt = run_import(tmp)
                finally:
                    try:
                        os.unlink(tmp)
                    except Exception:
                        pass
                s = rpt.get("summary", {})
                print("[import] 表格%d 文字%d 颜色%d 说明%d 警告%d 备份%s" % (
                    s.get("tablesUpdated", 0), s.get("cellTextChanges", 0), s.get("cellColorChanges", 0),
                    s.get("notesChanged", 0), s.get("warnings", 0), rpt.get("backup", "-")))
                out = json.dumps(rpt, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
            except Exception as e:
                out = json.dumps({"ok": False, "error": str(e)}, ensure_ascii=False).encode("utf-8")
                self.send_response(500)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(out)))
            self._cors()
            self.end_headers()
            self.wfile.write(out)
            return
        if path != "/api/save":
            self.send_response(404)
            self._cors()
            self.end_headers()
            return
        try:
            # 乐观锁（强制版本头）：后台保存必须携带 X-Base-Mtime 且与当前 data.js 一致。
            # 缺失头 = 旧缓存的后台页面（无版本校验逻辑），一律拦截，防止其内存/localStorage 旧数据覆盖
            base_mt = (self.headers.get("X-Base-Mtime") or "").strip()
            cur_mt = str(os.path.getmtime(os.path.join(ROOT, "data.js")))
            if not base_mt:
                body = json.dumps({"ok": False, "error": "conflict",
                                   "message": "保存被拦截：当前后台页面版本过旧（缺少数据版本校验），可能覆盖最新数据。请刷新后台页面（Cmd+R）后重新编辑保存。"},
                                  ensure_ascii=False).encode("utf-8")
                self.send_response(409)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self._cors()
                self.end_headers()
                self.wfile.write(body)
                print("[save-blocked] 拦截无版本头的保存（旧缓存后台页面），已拒绝")
                return
            if base_mt != cur_mt:
                body = json.dumps({"ok": False, "error": "conflict",
                                   "message": "数据已通过「导入新版PPT」更新过，本次保存已被拦截（防止旧数据覆盖导入结果）。请刷新后台页面载入最新数据后再编辑保存。"},
                                  ensure_ascii=False).encode("utf-8")
                self.send_response(409)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self._cors()
                self.end_headers()
                self.wfile.write(body)
                print("[save-blocked] 乐观锁拦截：后台数据早于当前 data.js（可能刚导入过PPT），已拒绝保存")
                return
            length = int(self.headers.get("Content-Length") or 0)
            data = json.loads(self.rfile.read(length).decode("utf-8"))
            out = "var DASH_DATA = " + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\n"
            with open(os.path.join(ROOT, "data.js"), "w", encoding="utf-8") as f:
                f.write(out)
            body = json.dumps({"ok": True, "bytes": len(out)}).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self._cors()
            self.end_headers()
            self.wfile.write(body)
            print("[saved] data.js updated (%d bytes)" % len(out))
        except Exception as e:
            body = json.dumps({"ok": False, "error": str(e)}).encode("utf-8")
            self.send_response(500)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self._cors()
            self.end_headers()
            self.wfile.write(body)

    def log_message(self, fmt, *args):
        sys.stderr.write("[%s] %s\n" % (self.address_string(), fmt % args))


def main():
    server = ThreadingHTTPServer(("127.0.0.1", PORT), DashHandler)
    url = "http://127.0.0.1:%d/index.html" % PORT
    print("=" * 56)
    print("  智慧零售交付月报看板 已启动")
    print("  正式看板：%s" % url)
    print("  管理后台：http://127.0.0.1:%d/admin.html" % PORT)
    print("  在后台修改并保存后，刷新正式看板即可同步")
    print("  关闭此窗口即停止服务（按 Ctrl+C）")
    print("=" * 56)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n服务已停止")


if __name__ == "__main__":
    if "--no-open" not in sys.argv:
        webbrowser.open("http://127.0.0.1:%d/index.html" % PORT)
    main()
