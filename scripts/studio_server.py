"""PPT Live Polish Studio Server:
- Multi-slide selector & on-demand headless PowerPoint COM 1080p rendering
- Direct DeepSeek API chat sidebar preloaded with ppt-live-polish Skill & active slide context
- One-click Apply Python code -> audit_slide.py -> COM re-render -> Undo support
"""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from pptx import Presentation

SKILL_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
SCRIPTS_DIR = os.path.join(SKILL_DIR, "scripts")
ASSETS_DIR = os.path.join(SKILL_DIR, "assets")
REFS_DIR = os.path.join(SKILL_DIR, "references")

sys.path.insert(0, SCRIPTS_DIR)
from audit_slide import audit_slide
from export_slide import export_slide


class StudioState:
    def __init__(self, pptx_path: str, work_dir: str):
        self.pptx_path = os.path.abspath(pptx_path)
        self.work_dir = os.path.abspath(work_dir)
        self.renders_dir = os.path.join(self.work_dir, "renders")
        self.undo_dir = os.path.join(self.work_dir, "undo")
        os.makedirs(self.renders_dir, exist_ok=True)
        os.makedirs(self.undo_dir, exist_ok=True)

        self.lock = threading.Lock()
        self.com_lock = threading.Lock()
        self.deck_version = int(time.time() * 1000)
        self.undo_stack = []
        self.rendered_cache = {}  # slide_num -> (deck_version, filename)

        with open(os.path.join(SKILL_DIR, "SKILL.md"), "r", encoding="utf-8") as f:
            self.skill_md = f.read()
        with open(os.path.join(REFS_DIR, "template_invariants.json"), "r", encoding="utf-8") as f:
            self.invariants_json = f.read()

    def list_slides(self):
        prs = Presentation(self.pptx_path)
        items = []
        for idx, slide in enumerate(prs.slides, start=1):
            title = ""
            for sh in slide.shapes:
                if sh.has_text_frame and sh.text_frame.text.strip():
                    txt = sh.text_frame.text.strip().replace("\n", " ")
                    if sh.name == "标题" or not title:
                        title = txt[:40]
                        if sh.name == "标题":
                            break
            items.append({"slide": idx, "title": title or f"第 {idx} 页"})
        return {
            "file": os.path.basename(self.pptx_path),
            "path": self.pptx_path,
            "count": len(items),
            "version": self.deck_version,
            "undo_count": len(self.undo_stack),
            "slides": items,
        }

    def dump_slide_context(self, slide_num: int) -> str:
        prs = Presentation(self.pptx_path)
        total = len(prs.slides)

        def fmt_slide(s_idx: int, detailed: bool):
            s = prs.slides[s_idx - 1]
            lines = [f"### 第 {s_idx} 页 / 共 {total} 页"]
            for i, el in enumerate(s.shapes._spTree):
                tag = el.tag.split("}")[-1]
                if tag in ("nvGrpSpPr", "grpSpPr"):
                    continue
                name = ""
                for nv in el.iter():
                    if nv.tag.endswith("cNvPr"):
                        name = nv.get("name", "")
                        break
                texts = "".join(t.text for t in el.iter() if t.tag.endswith("}t") and t.text).replace("\n", " / ").strip()
                if not detailed and not texts:
                    continue
                if detailed:
                    off = (0.0, 0.0)
                    ext = (0.0, 0.0)
                    got_off = got_ext = False
                    for node in el.iter():
                        if node.tag.endswith("}off") and not got_off:
                            off = (int(node.get("x", 0)) / 914400.0, int(node.get("y", 0)) / 914400.0)
                            got_off = True
                        if node.tag.endswith("}ext") and not got_ext:
                            ext = (int(node.get("cx", 0)) / 914400.0, int(node.get("cy", 0)) / 914400.0)
                            got_ext = True
                    szs = sorted(set(int(r.get("sz")) / 100.0 for r in el.iter() if r.tag.endswith("}rPr") and r.get("sz")))
                    lines.append(
                        f"- [{i}] <{tag}> {name!r} pos=({off[0]:.2f},{off[1]:.2f}) sz=({ext[0]:.2f}x{ext[1]:.2f}) fontSz={szs} txt={texts[:120]!r}"
                    )
                else:
                    lines.append(f"- {name!r}: {texts[:80]}")
            return "\n".join(lines)

        parts = []
        if slide_num > 1:
            parts.append("【上一页参考】\n" + fmt_slide(slide_num - 1, detailed=False))
        parts.append("【当前选中页（详细结构）】\n" + fmt_slide(slide_num, detailed=True))
        if slide_num < total:
            parts.append("【下一页参考】\n" + fmt_slide(slide_num + 1, detailed=False))
        return "\n\n".join(parts)

    def render_slide(self, slide_num: int, force: bool = False):
        with self.com_lock:
            cached = self.rendered_cache.get(slide_num)
            fname = f"slide_{slide_num}.png"
            fpath = os.path.join(self.renders_dir, fname)
            if force or not cached or cached[0] != self.deck_version or not os.path.exists(fpath):
                export_slide(
                    self.pptx_path,
                    slide_num,
                    self.renders_dir,
                    width=1920,
                    height=1080,
                    filename=fname,
                    write_meta=False,
                )
                self.rendered_cache[slide_num] = (self.deck_version, fname)
            audit = audit_slide(self.pptx_path, slide_num)
            return {
                "slide": slide_num,
                "version": self.deck_version,
                "image_url": f"/renders/{fname}?v={self.deck_version}",
                "audit": audit,
                "undo_count": len(self.undo_stack),
            }

    def apply_python_code(self, slide_num: int, code: str):
        with self.lock:
            # Save backup for undo
            backup_name = f"backup_{int(time.time() * 1000)}.pptx"
            backup_path = os.path.join(self.undo_dir, backup_name)
            shutil.copy2(self.pptx_path, backup_path)

            script_path = os.path.join(self.work_dir, "_last_apply.py")
            wrapper = (
                "import os, sys\n"
                f"sys.path.insert(0, {SCRIPTS_DIR!r})\n"
                f"PPTX_PATH = {self.pptx_path!r}\n"
                f"SLIDE_NUM = {slide_num}\n"
                f"SLIDE_IDX = {slide_num - 1}\n\n"
                + code
                + "\n"
            )
            with open(script_path, "w", encoding="utf-8") as f:
                f.write(wrapper)

            proc = subprocess.run(
                [sys.executable, script_path],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=45,
            )
            if proc.returncode != 0:
                # Rollback on execution failure
                shutil.copy2(backup_path, self.pptx_path)
                os.remove(backup_path)
                return {
                    "ok": False,
                    "stdout": proc.stdout,
                    "stderr": proc.stderr,
                    "error": f"脚本执行失败（exit={proc.returncode}），已自动回滚。",
                }

            self.undo_stack.append(backup_path)
            if len(self.undo_stack) > 15:
                old = self.undo_stack.pop(0)
                if os.path.exists(old):
                    os.remove(old)
            self.deck_version = int(time.time() * 1000)

        render_info = self.render_slide(slide_num, force=True)
        return {
            "ok": True,
            "stdout": proc.stdout,
            "stderr": proc.stderr,
            **render_info,
        }

    def undo(self, slide_num: int):
        with self.lock:
            if not self.undo_stack:
                return {"ok": False, "error": "没有可撤销的历史版本。"}
            backup_path = self.undo_stack.pop()
            shutil.copy2(backup_path, self.pptx_path)
            os.remove(backup_path)
            self.deck_version = int(time.time() * 1000)
        render_info = self.render_slide(slide_num, force=True)
        return {"ok": True, **render_info}

    def chat_deepseek(self, slide_num: int, history: list, model: str = "deepseek-chat"):
        api_key = os.environ.get("DEEPSEEK_API_KEY", "").strip()
        if not api_key:
            return {"ok": False, "error": "环境变量 DEEPSEEK_API_KEY 未设置。"}

        slide_ctx = self.dump_slide_context(slide_num)
        system_prompt = (
            self.skill_md
            + "\n\n# template_invariants.json\n"
            + self.invariants_json
            + "\n\n# 代码执行环境约定（当用户要求你直接修改当前页时）\n"
            + "- 请在回复中给出一个完整的 ```python ... ``` 代码块。\n"
            + "- 运行环境已预定义变量 `PPTX_PATH`（当前 .pptx 路径）、`SLIDE_NUM`（1-based 页码）、`SLIDE_IDX`（0-based 索引），且 `scripts/` 已加入 `sys.path`，可直接 `import ppt_primitives as P`。\n"
            + "- 你的脚本必须：`prs = Presentation(PPTX_PATH)` -> 修改 `prs.slides[SLIDE_IDX]` -> `prs.save(PPTX_PATH)`。\n"
            + "- 修改已有元素时优先保留原生 `标题`、`导语`、原生 `卡片`/`卡片标题` 风格，不要新建全屏遮挡背景。\n"
            + "- 严格遵守 Layer 1 硬骨架不变量（导语 27pt/114% 在 (0.43,1.14)、安全区 y<=6.98、无重叠、字体>=14pt），在 Layer 2 自由发挥创意。\n"
            + "- 若用户只是让你提建议或讨论，则不要输出 ```python 代码块。\n\n"
            + "# 当前演示文稿上下文\n"
            + slide_ctx
        )

        messages = [{"role": "system", "content": system_prompt}]
        for m in history[-12:]:
            role = m.get("role")
            content = m.get("content", "")
            if role in ("user", "assistant") and content:
                messages.append({"role": role, "content": content})

        payload = {
            "model": model,
            "messages": messages,
            "temperature": 0.4,
        }
        req = urllib.request.Request(
            "https://api.deepseek.com/chat/completions",
            data=json.dumps(payload).encode("utf-8"),
            headers={
                "Content-Type": "application/json",
                "Authorization": f"Bearer {api_key}",
            },
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=120) as resp:
                data = json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            err_body = e.read().decode("utf-8", errors="replace")
            return {"ok": False, "error": f"DeepSeek HTTP {e.code}: {err_body[:300]}"}
        except Exception as e:
            return {"ok": False, "error": f"DeepSeek 请求失败: {e}"}

        msg = data["choices"][0]["message"]
        reply = msg.get("content") or ""
        reasoning = msg.get("reasoning_content") or ""
        code_blocks = re.findall(r"```python\s*\n(.*?)```", reply, flags=re.S)
        return {
            "ok": True,
            "reply": reply,
            "reasoning": reasoning,
            "code": code_blocks[-1].strip() if code_blocks else None,
            "usage": data.get("usage", {}),
        }


def make_handler(state: StudioState):
    class Handler(BaseHTTPRequestHandler):
        def _send_json(self, obj, status=200):
            body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def _send_file(self, path, content_type):
            if not os.path.exists(path):
                self.send_error(404)
                return
            with open(path, "rb") as f:
                data = f.read()
            self.send_response(200)
            self.send_header("Content-Type", content_type)
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

        def log_message(self, format, *args):
            pass

        def do_GET(self):
            parsed = urllib.parse.urlparse(self.path)
            if parsed.path in ("/", "/index.html"):
                self._send_file(os.path.join(ASSETS_DIR, "studio.html"), "text/html; charset=utf-8")
            elif parsed.path == "/api/slides":
                self._send_json(state.list_slides())
            elif parsed.path == "/api/render":
                qs = urllib.parse.parse_qs(parsed.query)
                snum = int(qs.get("slide", ["1"])[0])
                force = qs.get("force", ["0"])[0] == "1"
                try:
                    self._send_json(state.render_slide(snum, force=force))
                except Exception as e:
                    self._send_json({"ok": False, "error": str(e)}, status=500)
            elif parsed.path.startswith("/renders/"):
                fname = os.path.basename(parsed.path)
                self._send_file(os.path.join(state.renders_dir, fname), "image/png")
            else:
                self.send_error(404)

        def do_POST(self):
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length) if length > 0 else b"{}"
            try:
                body = json.loads(raw.decode("utf-8"))
            except Exception:
                self._send_json({"ok": False, "error": "Invalid JSON"}, status=400)
                return

            if self.path == "/api/chat":
                snum = int(body.get("slide", 1))
                history = body.get("history", [])
                model = body.get("model", "deepseek-chat")
                res = state.chat_deepseek(snum, history, model=model)
                self._send_json(res, status=200 if res.get("ok") else 500)
            elif self.path == "/api/apply":
                snum = int(body.get("slide", 1))
                code = body.get("code", "")
                res = state.apply_python_code(snum, code)
                self._send_json(res, status=200 if res.get("ok") else 400)
            elif self.path == "/api/undo":
                snum = int(body.get("slide", 1))
                res = state.undo(snum)
                self._send_json(res, status=200 if res.get("ok") else 400)
            else:
                self.send_error(404)

    return Handler


def main():
    parser = argparse.ArgumentParser(description="PPT Live Polish Studio Server")
    parser.add_argument("--pptx", required=True, help="Working .pptx path")
    parser.add_argument("--work-dir", required=True, help="Cache & undo directory")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    args = parser.parse_args()

    state = StudioState(args.pptx, args.work_dir)
    server = ThreadingHTTPServer((args.host, args.port), make_handler(state))
    print(f"PPT Live Studio running at http://{args.host}:{args.port} | pptx={args.pptx}")
    server.serve_forever()


if __name__ == "__main__":
    main()
