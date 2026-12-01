#!/usr/bin/env python3
"""
带 CORS 的本地静态服务器 —— 用于在 EdgeEver 中通过 Manifest 直链安装插件。

用法（在本仓库根目录，即 manifest.json 与 main.js 所在目录运行）：
    python3 serve_cors.py --port 8080

然后 EdgeEver 输入框填：
    http://<本机IP>:8080/manifest.json

说明：EdgeEver 从不同源（其 http://<host>:8787）拉取 manifest.json 和 main.js，
默认静态服务器不带 Access-Control-Allow-Origin 会被浏览器拦截；本脚本统一加上 CORS 头。
"""
import argparse
import functools
import http.server
import socketserver


class CORSRequestHandler(http.server.SimpleHTTPRequestHandler):
    def end_headers(self):
        # 允许任意来源跨域读取（EdgeEver 以 credentials:"omit" 拉取，无需 Cookie）
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, HEAD, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "*")
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def do_OPTIONS(self):  # 预检请求
        self.send_response(204)
        self.end_headers()

    def log_message(self, fmt, *args):
        # 精简日志
        print("[serve] " + (fmt % args))


def main():
    parser = argparse.ArgumentParser(description="CORS-enabled static server for EdgeEver plugin install")
    parser.add_argument("--port", type=int, default=8080)
    parser.add_argument("--bind", default="0.0.0.0")
    parser.add_argument("--dir", default=".", help="要服务的目录（默认当前目录）")
    args = parser.parse_args()

    handler = functools.partial(CORSRequestHandler, directory=args.dir)
    with socketserver.ThreadingTCPServer((args.bind, args.port), handler) as httpd:
        print(f"Serving '{args.dir}' at http://{args.bind}:{args.port}  (CORS: *)")
        print(f"EdgeEver 安装地址: http://<本机IP>:{args.port}/manifest.json")
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            print("\nstopped")


if __name__ == "__main__":
    main()
