"""论文格式一键排版 —— 本地 Web UI 后端。

纯标准库（http.server），复用 src/ 的排版引擎，全部在内存中操作。
启动后浏览器访问 http://127.0.0.1:PORT 即可使用。

API：
  GET  /                        → 前端页面
  POST /api/format              → 单篇排版：multipart draft(必填) + template(可选)
                                 成功 → JSON {ok, docx_b64, report, soft}
                                 失败 → JSON {error, ...}
  POST /api/batch               → 批量排版：multipart drafts(多个,必填) + template(可选)
                                 立即返回 JSON {ok, job, total}，后台线程处理
  GET  /api/batch/progress?job= → 轮询进度：{status, done, total, current_name}
  GET  /api/batch/result?job=   → 任务完成时返回 zip（已排版文档 + 汇总报告）
  POST /api/template-info       → 模板规则预览：multipart template
                                 返回 JSON {ok, rules: {...}}
"""
from __future__ import annotations

import base64
import io
import json
import mimetypes
import os
import sys
import tempfile
import threading
import time
import traceback
import uuid
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse, parse_qs

# 确保能 import src.*（打包 exe 时也在同目录）
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from docx import Document  # noqa: E402

from src.fileio import load_draft_bytes  # noqa: E402
from src.formatter import format_document  # noqa: E402
from src.rules import default_rules  # noqa: E402
from src.structure import detect_regions  # noqa: E402
from src.template_parser import extract_rules  # noqa: E402
from src.verify import compare, snapshot  # noqa: E402

STATIC_DIR = Path(__file__).resolve().parent / "static"

# 上传大小上限（docx 一般几 MB，模板可能 2MB+，给 50MB 余量）
MAX_UPLOAD = 50 * 1024 * 1024
# 批量上限：一次最多处理 20 篇
MAX_BATCH = 20
# 批量任务表：job_id -> {status, done, total, current_name, zip_b64, report, error, created}
# 本地单用户工具，进程内内存足够；保留最近 20 个任务。
_BATCH_JOBS: dict[str, dict] = {}


def _load_docx(data: bytes) -> Document:
    """从字节加载 docx（不落盘）。"""
    return Document(io.BytesIO(data))


def format_bytes(draft_bytes: bytes, template_bytes: bytes | None,
                 replace_placeholder: bool = False):
    """内存排版，返回 (输出 docx 字节, 报告 md, 硬差异列表, 软差异列表)。

    支持 docx / txt / md 草稿（txt/md 自动转 docx 后排版）。
    草稿类型非法时抛 ValueError（消息面向用户）。
    """
    doc = load_draft_bytes(draft_bytes)
    before = snapshot(doc)

    rules = default_rules()
    if template_bytes is not None:
        tdoc = _load_docx(template_bytes)
        rules = extract_rules(target_rules=rules, source_doc=tdoc)

    regions, _ = detect_regions(doc, rules)
    result = format_document(doc, rules, regions,
                             remove_placeholder=replace_placeholder)

    hard, soft = compare(before, snapshot(doc))

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue(), result.markdown(), hard, soft


def format_bytes_batch(drafts: list[tuple[str, bytes]], template_bytes: bytes | None,
                       on_progress=None):
    """批量排版：返回 (zip 字节, 汇总报告文本)。

    drafts: [(文件名, 字节), ...]
    on_progress(done, total, name): 进度回调（每完成一篇调用一次）。
    """
    total = len(drafts)
    lines = ["# 批量排版报告", ""]
    ok_count = 0

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, (fname, data) in enumerate(drafts, start=1):
            try:
                out_bytes, report_md, hard, soft = format_bytes(data, template_bytes)
                if hard:
                    raise ValueError(f"内容校验未通过：{'；'.join(hard[:3])}。"
                                     "请单独处理该文件（可能含需人工确认的改动）")
                out_name = f"已排版_{Path(fname).stem}.docx"
                zf.writestr(out_name, out_bytes)
                zf.writestr(f"报告_{Path(fname).stem}.md", report_md)
                lines.append(f"- ✅ {fname} → {out_name}")
                ok_count += 1
            except Exception as e:  # noqa: BLE001 —— 单篇失败不拖垮整批
                lines.append(f"- ❌ {fname}：{e}")
            if on_progress:
                on_progress(i, total, fname)

        lines.append("")
        lines.append(f"共 {total} 篇：成功 {ok_count} 篇，失败 {total - ok_count} 篇。")
        zf.writestr("批量排版报告.txt", "\n".join(lines))

    return zip_buf.getvalue(), "\n".join(lines)


def template_rules_summary(template_bytes: bytes) -> dict:
    """从模板 docx 提取规则并整理成前端可展示的摘要 JSON。"""
    tdoc = _load_docx(template_bytes)
    rules = extract_rules(target_rules=default_rules(), source_doc=tdoc)

    def ts(t) -> dict:
        return {
            "font": t.font_name or "",
            "font_ascii": t.font_name_ascii or "",
            "size": t.font_size_pt,
            "bold": t.bold,
            "line_spacing": t.line_spacing,
            "alignment": t.alignment or "",
        }

    out = {
        "body": ts(rules.body_text),
        "headings": {str(lvl): ts(r.text_style) for lvl, r in sorted(rules.headings.items())},
        "page": None,
    }
    if rules.page is not None:
        p = rules.page
        out["page"] = {
            "width_mm": p.page_width_mm,
            "height_mm": p.page_height_mm,
            "margin_top": p.margin_top_mm,
            "margin_bottom": p.margin_bottom_mm,
            "margin_left": p.margin_left_mm,
            "margin_right": p.margin_right_mm,
        }
    return out


class Handler(BaseHTTPRequestHandler):
    server_version = "PaperFormat/1.0"

    # ---- 工具 ----
    def _send_json(self, status: int, obj: dict):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, html: bytes):
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(html)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(html)

    def _send_docx(self, data: bytes, filename: str):
        """发送 docx 下载。中文文件名用 RFC 5987 filename* 传输，
        HTTP 头只允许 latin-1，直接写中文会崩。"""
        import urllib.parse
        self.send_response(200)
        self.send_header("Content-Type",
                         "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        # ASCII 兜底名 + UTF-8 编码名（RFC 5987）
        ascii_name = "formatted.docx"
        encoded = urllib.parse.quote(filename)
        self.send_header("Content-Disposition",
                         f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{encoded}")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def _send_zip(self, data: bytes, filename: str):
        """发送 zip 下载（中文文件名用 RFC 5987 filename*）。"""
        import urllib.parse
        self.send_response(200)
        self.send_header("Content-Type", "application/zip")
        ascii_name = "batch.zip"
        encoded = urllib.parse.quote(filename)
        self.send_header("Content-Disposition",
                         f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{encoded}")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    # ---- 路由 ----
    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/":
            idx = STATIC_DIR / "index.html"
            if idx.exists():
                self._send_html(idx.read_bytes())
            else:
                self._send_json(500, {"error": "前端文件缺失: static/index.html"})
            return
        if path == "/api/batch/progress":
            self._handle_batch_progress()
            return
        if path == "/api/batch/result":
            self._handle_batch_result()
            return
        self._send_json(404, {"error": "not found"})

    def do_POST(self):
        path = urlparse(self.path).path
        if path == "/api/format":
            self._handle_format()
            return
        if path == "/api/batch":
            self._handle_batch()
            return
        if path == "/api/template-info":
            self._handle_template_info()
            return
        self._send_json(404, {"error": "not found"})

    def _handle_format(self):
        try:
            length = int(self.headers.get("Content-Length", 0))
            if length <= 0 or length > MAX_UPLOAD:
                self._send_json(400, {"error": "请求体过大或为空（上限 50MB）"})
                return
            body = self.rfile.read(length)

            # 解析 multipart/form-data
            ctype = self.headers.get("Content-Type", "")
            boundary = None
            if "boundary=" in ctype:
                boundary = ctype.split("boundary=", 1)[1].strip('"').encode()
            if not boundary:
                self._send_json(400, {"error": "请求不是 multipart/form-data"})
                return

            parts = self._parse_multipart(body, boundary)
            draft_bytes = parts.get("draft")
            template_bytes = parts.get("template")
            replace = parts.get("replace_placeholder") == "true"

            if not draft_bytes:
                self._send_json(400, {"error": "缺少草稿文件（字段 draft）"})
                return

            out_bytes, report_md, hard, soft = format_bytes(
                draft_bytes, template_bytes, replace_placeholder=replace)

            if hard:
                # 内容差异：默认拒绝（与 CLI 一致），由前端提示
                self._send_json(422, {
                    "ok": False,
                    "error": "内容校验未通过",
                    "hard": hard,
                    "soft": soft,
                    "report": report_md,
                    "hint": "排版可能改动正文内容，已中止。若确认是预期（如删除占位目录），请勾选“允许替换占位目录”重试。",
                })
                return

            # 成功：返回 JSON（含 base64 docx + 修改报告），前端解码下载并展示报告
            import base64
            self._send_json(200, {
                "ok": True,
                "filename": "已排版.docx",
                "docx_b64": base64.b64encode(out_bytes).decode("ascii"),
                "report": report_md,
                "soft": soft,
            })
        except ValueError as e:
            # 用户输入问题（类型不识别/加密/老格式等）→ 400，消息即面向用户的提示
            self._send_json(400, {"error": str(e)})
        except Exception as e:  # noqa: BLE001
            tb = traceback.format_exc()
            print(f"[server] 排版失败: {e}\n{tb}", file=sys.stderr)
            self._send_json(500, {"error": f"排版失败：{e}"})

    def _handle_template_info(self):
        """POST /api/template-info：解析模板规则，返回前端可展示的 JSON。"""
        try:
            length = int(self.headers.get("Content-Length", 0))
            if length <= 0 or length > MAX_UPLOAD:
                self._send_json(400, {"error": "请求体过大或为空（上限 50MB）"})
                return
            body = self.rfile.read(length)
            ctype = self.headers.get("Content-Type", "")
            boundary = None
            if "boundary=" in ctype:
                boundary = ctype.split("boundary=", 1)[1].strip('"').encode()
            if not boundary:
                self._send_json(400, {"error": "请求不是 multipart/form-data"})
                return
            parts = self._parse_multipart(body, boundary)
            template_bytes = parts.get("template")
            if not template_bytes:
                self._send_json(400, {"error": "缺少模板文件（字段 template）"})
                return
            if template_bytes[:2] != b"PK":
                self._send_json(400, {"error": "模板不是有效的 docx 文件"})
                return
            rules = template_rules_summary(template_bytes)
            self._send_json(200, {"ok": True, "rules": rules})
        except Exception as e:  # noqa: BLE001
            tb = traceback.format_exc()
            print(f"[server] 模板解析失败: {e}\n{tb}", file=sys.stderr)
            self._send_json(500, {"error": f"模板解析失败：{e}"})

    def _handle_batch(self):
        """POST /api/batch：接收多篇草稿，后台线程排版，返回 job id 供轮询进度。"""
        try:
            length = int(self.headers.get("Content-Length", 0))
            if length <= 0 or length > MAX_UPLOAD:
                self._send_json(400, {"error": "请求体过大或为空（上限 50MB）"})
                return
            body = self.rfile.read(length)
            ctype = self.headers.get("Content-Type", "")
            boundary = None
            if "boundary=" in ctype:
                boundary = ctype.split("boundary=", 1)[1].strip('"').encode()
            if not boundary:
                self._send_json(400, {"error": "请求不是 multipart/form-data"})
                return

            drafts = []
            template_bytes = None
            for name, filename, content in self._parse_multipart_parts(body, boundary):
                if name == "drafts":
                    fname = filename or f"草稿{len(drafts) + 1}.docx"
                    drafts.append((fname, content))
                elif name == "template":
                    template_bytes = content

            if not drafts:
                self._send_json(400, {"error": "缺少草稿文件（字段 drafts，可多选）"})
                return
            if len(drafts) > MAX_BATCH:
                self._send_json(400, {"error": f"一次最多 {MAX_BATCH} 篇，当前选了 {len(drafts)} 篇"})
                return
            # 不做整批预检：格式识别逐篇进行（支持 docx/txt/md 混投），
            # 单篇失败记入汇总报告，不拖垮整批。

            job_id = uuid.uuid4().hex[:12]
            job = {
                "id": job_id,
                "status": "running",
                "done": 0,
                "total": len(drafts),
                "current_name": "",
                "zip_b64": None,
                "report": "",
                "error": None,
                "created": time.time(),
            }
            _BATCH_JOBS[job_id] = job
            # 内存任务表防膨胀：只留最近 20 个
            if len(_BATCH_JOBS) > 20:
                for old_id in sorted(_BATCH_JOBS, key=lambda k: _BATCH_JOBS[k]["created"])[:len(_BATCH_JOBS) - 20]:
                    _BATCH_JOBS.pop(old_id, None)

            def worker():
                try:
                    def on_progress(done, total, name):
                        job["done"] = done
                        job["total"] = total
                        job["current_name"] = name or ""

                    zip_bytes, report = format_bytes_batch(drafts, template_bytes, on_progress)
                    job["zip_b64"] = base64.b64encode(zip_bytes).decode("ascii")
                    job["report"] = report
                    job["status"] = "done"
                except Exception as e:  # noqa: BLE001
                    job["error"] = str(e)
                    job["status"] = "error"

            threading.Thread(target=worker, daemon=True).start()
            self._send_json(200, {"ok": True, "job": job_id, "total": len(drafts)})
        except Exception as e:  # noqa: BLE001
            tb = traceback.format_exc()
            print(f"[server] 批量排版启动失败: {e}\n{tb}", file=sys.stderr)
            self._send_json(500, {"error": f"批量排版失败：{e}"})

    def _handle_batch_progress(self):
        """GET /api/batch/progress?job=<id>：返回任务进度。"""
        qs = parse_qs(urlparse(self.path).query)
        job_id = (qs.get("job") or [""])[0]
        job = _BATCH_JOBS.get(job_id)
        if not job:
            self._send_json(404, {"error": "任务不存在或已过期"})
            return
        self._send_json(200, {
            "ok": True,
            "status": job["status"],
            "done": job["done"],
            "total": job["total"],
            "current_name": job["current_name"],
            "error": job["error"],
            "report": job.get("report", "") if job["status"] == "done" else "",
        })

    def _handle_batch_result(self):
        """GET /api/batch/result?job=<id>：任务完成后返回 zip 下载。"""
        qs = parse_qs(urlparse(self.path).query)
        job_id = (qs.get("job") or [""])[0]
        job = _BATCH_JOBS.get(job_id)
        if not job:
            self._send_json(404, {"error": "任务不存在或已过期"})
            return
        if job["status"] == "running":
            self._send_json(409, {"error": "任务仍在处理中，请稍后再试"})
            return
        if job["status"] == "error":
            self._send_json(500, {"error": job["error"] or "批量排版失败"})
            return
        zip_bytes = base64.b64decode(job["zip_b64"])
        _BATCH_JOBS.pop(job_id, None)  # 下载后即弃，释放内存
        self._send_zip(zip_bytes, "批量排版结果.zip")

    # ---- multipart 解析 ----
    def _parse_multipart_parts(self, body: bytes, boundary: bytes) -> list:
        """极简 multipart 解析：返回 [(字段名, 文件名或 None, 内容字节), ...]。

        注意：绝不 strip 文件内容本身（二进制 docx 首尾可能是 \\r\\n），
        只精确移除每个 part 尾部紧跟的下一个分隔符前的 CRLF。
        同名重复字段全部保留（批量上传多个草稿共用字段名 drafts）。
        """
        parts = []
        delim = b"--" + boundary
        # body 形如：delim \r\n header \r\n\r\n content \r\n delim \r\n ... \r\n delim--
        chunks = body.split(delim)
        for chunk in chunks:
            if chunk in (b"", b"--", b"\r\n", b"--\r\n"):
                continue
            # part 开头是 \r\n（上一分隔符之后）
            if chunk.startswith(b"\r\n"):
                chunk = chunk[2:]
            if b"\r\n\r\n" not in chunk:
                continue
            header_part, content = chunk.split(b"\r\n\r\n", 1)
            # content 尾部是 \r\n（下一个分隔符之前的分隔）——只去掉这一个，不动内容本身
            if content.endswith(b"\r\n"):
                content = content[:-2]
            # 取 name / filename（Content-Disposition 大小写不敏感）
            name = None
            filename = None
            for line in header_part.split(b"\r\n"):
                line_l = line.lower()
                if line_l.startswith(b"content-disposition:"):
                    for seg in line.split(b";"):
                        seg = seg.strip()
                        seg_l = seg.lower()
                        if seg_l.startswith(b'name="'):
                            name = seg.split(b'"', 2)[1]
                        elif seg_l.startswith(b'filename="'):
                            filename = seg.split(b'"', 2)[1]
            if name:
                # 字段名/文件名解码为 str（multipart 头里的 name 是字节）
                try:
                    name = name.decode("utf-8")
                    if filename:
                        filename = filename.decode("utf-8")
                except UnicodeDecodeError:
                    continue
                parts.append((name, filename, content))
        return parts

    def _parse_multipart(self, body: bytes, boundary: bytes) -> dict:
        """单值视图：返回 {字段名: 最后一个内容}，兼容单文件上传。"""
        return {name: content for name, _fn, content in self._parse_multipart_parts(body, boundary)}


def serve(port: int = 8765, open_browser: bool = True) -> None:
    try:
        server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    except OSError as e:
        print(f"[错误] 无法在端口 {port} 启动服务：{e}")
        print("[提示] 端口可能被占用，请用 --port 指定其他端口（如 --port 9000）。")
        return
    url = f"http://127.0.0.1:{port}"
    print(f"[OK] 论文格式排版助手已启动：{url}")
    print("[提示] 关闭本窗口即停止服务。排版在本地完成，文档不会上传到任何服务器。")

    if open_browser:
        import webbrowser
        try:
            webbrowser.open(url)
        except Exception:  # noqa: BLE001
            pass

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n[提示] 已停止。")
        server.server_close()


if __name__ == "__main__":
    import argparse

    p = argparse.ArgumentParser(description="论文格式排版助手 Web UI")
    p.add_argument("--port", type=int, default=8765, help="监听端口（默认 8765）")
    p.add_argument("--no-browser", action="store_true", help="不自动打开浏览器")
    args = p.parse_args()
    serve(port=args.port, open_browser=not args.no_browser)
