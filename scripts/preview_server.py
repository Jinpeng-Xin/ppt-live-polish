"""Lightweight HTTP server for the zero-flicker PPT live preview board."""

import argparse
import functools
import http.server
import os
import shutil
import socketserver


def serve_preview(preview_dir: str, host: str = "127.0.0.1", port: int = 8765):
    preview_abs = os.path.abspath(preview_dir)
    os.makedirs(preview_abs, exist_ok=True)

    index_dst = os.path.join(preview_abs, "index.html")
    if not os.path.exists(index_dst):
        asset_src = os.path.abspath(
            os.path.join(os.path.dirname(__file__), "..", "assets", "index.html")
        )
        if os.path.exists(asset_src):
            shutil.copy2(asset_src, index_dst)

    handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=preview_abs)
    with socketserver.TCPServer((host, port), handler) as httpd:
        print(f"PPT Live Preview serving {preview_abs} at http://{host}:{port}")
        httpd.serve_forever()


def main():
    parser = argparse.ArgumentParser(description="Serve the PPT live preview board.")
    parser.add_argument("--dir", required=True, help="Directory containing slide_preview.png and meta.json")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    args = parser.parse_args()
    serve_preview(args.dir, host=args.host, port=args.port)


if __name__ == "__main__":
    main()
