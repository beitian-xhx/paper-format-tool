"""Web API 集成测试：单篇 / 批量 / 模板预览 三条链路（纯标准库 urllib，本地起真实服务）。

运行：python tests/webapi_test.py
返回码：0 = 全部通过，1 = 有失败。
"""
import base64
import io
import json
import sys
import threading
import time
import urllib.error
import urllib.request
import zipfile
from http.server import ThreadingHTTPServer
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT))

from webui.server import Handler  # noqa: E402

RESULTS: list = []


def check(name: str, cond: bool, detail: str = "") -> bool:
    tag = "PASS" if cond else "FAIL"
    RESULTS.append((name, cond))
    print(f"[{tag}] {name}" + (f"  <- {detail}" if detail and not cond else ""))
    return cond


def _multipart_body(fields, boundary: str) -> bytes:
    """fields: [(name, filename_or_None, content_bytes), ...]"""
    buf = io.BytesIO()
    for name, filename, content in fields:
        buf.write(f"--{boundary}\r\n".encode())
        if filename:
            disp = f'Content-Disposition: form-data; name="{name}"; filename="{filename}"\r\n'
        else:
            disp = f'Content-Disposition: form-data; name="{name}"\r\n'
        buf.write(disp.encode())
        buf.write(b"Content-Type: application/octet-stream\r\n\r\n")
        buf.write(content)
        buf.write(b"\r\n")
    buf.write(f"--{boundary}--\r\n".encode())
    return buf.getvalue()


def _make_real_doc() -> bytes | None:
    """用本机 Word COM 生成一个真实的 .doc（python-docx 造 docx → COM 另存 .doc）。

    本机没有 Word/WPS COM 时返回 None（测试跳过该项）。
    """
    import shutil
    import subprocess
    import tempfile
    from docx import Document as _D

    tmp = Path(tempfile.mkdtemp(prefix="pf_docgen_"))
    try:
        src = tmp / "d.docx"
        d = _D()
        d.add_heading("第一章 绪论", level=1)
        d.add_paragraph("1.1 研究背景")
        d.add_paragraph("这是用于测试 .doc 自动转换的正文内容。")
        d.save(src)
        dst = tmp / "real.doc"
        script = (
            "import sys\n"
            "try:\n"
            "    import win32com.client as wc\n"
            "except Exception:\n"
            "    sys.exit(2)\n"
            "app = wc.DispatchEx('Word.Application')\n"
            "app.Visible = False; app.DisplayAlerts = 0\n"
            "doc = app.Documents.Open(str(sys.argv[1]))\n"
            "doc.SaveAs2(str(sys.argv[2]), FileFormat=0)  # 0 = .doc\n"
            "doc.Close(False); app.Quit()\n"
        )
        r = subprocess.run([sys.executable, "-c", script, str(src), str(dst)],
                           capture_output=True, timeout=60)
        if r.returncode != 0 or not dst.exists():
            return None
        return dst.read_bytes()
    except Exception:  # noqa: BLE001
        return None
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def post(base: str, path: str, fields) -> tuple[int, bytes]:
    boundary = "----webapi" + str(int(time.time() * 1000))
    req = urllib.request.Request(
        base + path, data=_multipart_body(fields, boundary), method="POST")
    req.add_header("Content-Type", f"multipart/form-data; boundary={boundary}")
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            return resp.status, resp.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()


def get(base: str, path: str) -> tuple[int, bytes]:
    try:
        with urllib.request.urlopen(base + path, timeout=30) as resp:
            return resp.status, resp.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()


def main() -> int:
    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    port = server.server_address[1]
    threading.Thread(target=server.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{port}"

    draft = (ROOT / "samples/draft_sample.docx").read_bytes()
    templ = (ROOT / "samples/template_sample.docx").read_bytes()
    assert draft[:2] == b"PK" and templ[:2] == b"PK", "样例文件不是 docx"

    # 1) 首页
    st, body = get(base, "/")
    check("GET / 返回前端页面", st == 200 and b"<html" in body.lower())

    # 2) 模板规则预览
    st, body = post(base, "/api/template-info", [("template", "t.docx", templ)])
    ok = st == 200
    rules = {}
    if ok:
        try:
            rules = json.loads(body)["rules"]
        except Exception:
            ok = False
    check("template-info 成功返回规则", ok and rules.get("body", {}).get("size"))
    check("template-info 含页边距", ok and rules.get("page", {}) and "margin_left" in rules["page"])

    st, body = post(base, "/api/template-info", [])
    check("template-info 缺模板报 400", st == 400)

    # 3) 单篇排版
    st, body = post(base, "/api/format", [("draft", "论文.docx", draft)])
    ok = st == 200
    docx_bytes = b""
    if ok:
        try:
            docx_bytes = base64.b64decode(json.loads(body)["docx_b64"])
        except Exception:
            ok = False
    check("单篇 format 成功且返回 docx", ok and docx_bytes[:2] == b"PK")
    # 纯文本字节（哪怕扩展名是 docx）→ 按 txt 草稿成功处理
    st, body = post(base, "/api/format", [("draft", "plain.docx", b"not a docx but plain text")])
    check("纯文本字节按 txt 草稿成功处理", st == 200)
    # 真正的二进制垃圾 → 400
    st, body = post(base, "/api/format",
                    [("draft", "bin.docx", b"\x00\x01\x02\x03\x04\x05\x06\x07\x08" + b"\xff" * 64)])
    check("二进制非法文件报 400", st == 400)

    # 3.1) 格式适配：txt 草稿 → 成功输出 docx
    txt = "第一章 绪论\n1.1 背景\n这是 txt 草稿正文。\n参考文献\n[1] 张三. 论文. 2024.\n".encode("utf-8")
    st, body = post(base, "/api/format", [("draft", "草稿.txt", txt)])
    ok = st == 200
    docx_bytes = b""
    if ok:
        try:
            docx_bytes = base64.b64decode(json.loads(body)["docx_b64"])
        except Exception:
            ok = False
    check("txt 草稿成功转 docx 输出", ok and docx_bytes[:2] == b"PK")

    # 3.2) 假 docx（HTML 改名）：带正文 → 提取文本并成功排版；空导航页 → 400
    html_fake = ("<html><body><h1>第一章 绪论</h1><p>这是从网页保存的正文。</p></body></html>"
                 .encode("utf-8"))
    st, body = post(base, "/api/format", [("draft", "论文.docx", html_fake)])
    ok = st == 200
    docx_bytes = b""
    if ok:
        try:
            docx_bytes = base64.b64decode(json.loads(body)["docx_b64"])
        except Exception:
            ok = False
    check("HTML 假 docx 提取正文成功输出 docx", ok and docx_bytes[:2] == b"PK")
    html_empty = "<html><head><title>首页</title></head><body></body></html>".encode("utf-8")
    st, body = post(base, "/api/format", [("draft", "空.docx", html_empty)])
    check("空 HTML（无正文）报 400", st == 400)

    # 3.3) RTF → 提取正文成功输出 docx
    rtf = r"{\rtf1\ansi\ansicpg936 {\b \u31532?\u19968?\u31456?} \par \u27491?\u25991? \par }".encode("utf-8")
    st, body = post(base, "/api/format", [("draft", "草稿.rtf", rtf)])
    ok = st == 200
    docx_bytes = b""
    if ok:
        try:
            docx_bytes = base64.b64decode(json.loads(body)["docx_b64"])
        except Exception:
            ok = False
    check("RTF 提取正文成功输出 docx", ok and docx_bytes[:2] == b"PK")

    # 3.3b) 真实 .doc（本机 Word COM 生成）→ 自动转换成功输出 docx
    real_doc = _make_real_doc()
    if real_doc is None:
        print("[SKIP] 真实 .doc 用例（本机无 Word/WPS COM）")
    else:
        st, body = post(base, "/api/format", [("draft", "真实论文.doc", real_doc)])
        ok = st == 200
        docx_bytes = b""
        if ok:
            try:
                docx_bytes = base64.b64decode(json.loads(body)["docx_b64"])
            except Exception:
                ok = False
        check("真实 .doc 自动转换成功输出 docx", ok and docx_bytes[:2] == b"PK")

    # 3.3c) 纯 OLE 头（无流名，无法识别为 .doc）→ 400 提示另存为 docx
    ole_only = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 256
    st, body = post(base, "/api/format", [("draft", "旧文件.doc", ole_only)])
    check("OLE 老格式报 400 且提示另存 docx", st == 400 and "docx" in body.decode("utf-8", "replace"))

    # 3.4) 批量混投 docx + txt + 损坏文件：docx/txt 成功，损坏记入汇总
    st, body = post(base, "/api/batch", [
        ("drafts", "a.docx", draft),
        ("drafts", "b.txt", txt),
        ("drafts", "c.docx", b"\x00\x01not a file"),
    ])
    job_id = ""
    if st == 200:
        try:
            job_id = json.loads(body)["job"]
        except Exception:
            pass
    if job_id:
        deadline = time.time() + 60
        while time.time() < deadline:
            info = json.loads(get(base, f"/api/batch/progress?job={job_id}")[1])
            if info.get("status") in ("done", "error"):
                break
            time.sleep(0.1)
        st, body = get(base, f"/api/batch/result?job={job_id}")
        if st == 200 and body[:2] == b"PK":
            report = zipfile.ZipFile(io.BytesIO(body)).read("批量排版报告.txt").decode("utf-8")
            check("批量混投 docx+txt：成功 2 篇失败 1 篇",
                  "成功 2 篇" in report and "失败 1 篇" in report, report[-80:])
            names = zipfile.ZipFile(io.BytesIO(body)).namelist()
            check("批量混投：txt 也产出已排版 docx",
                  any(n.startswith("已排版_b") and n.endswith(".docx") for n in names))
        else:
            check("批量混投 docx+txt：返回 zip", False, f"st={st}")

    # 4) 批量排版：2 篇
    st, body = post(base, "/api/batch", [
        ("drafts", "甲稿.docx", draft),
        ("drafts", "乙稿.docx", draft),
        ("template", "t.docx", templ),
    ])
    job_id = ""
    if st == 200:
        try:
            job_id = json.loads(body)["job"]
        except Exception:
            pass
    check("批量 POST 返回 job id", bool(job_id))

    zip_bytes = b""
    if job_id:
        deadline = time.time() + 60
        while time.time() < deadline:
            st, body = get(base, f"/api/batch/progress?job={job_id}")
            info = json.loads(body)
            if info.get("status") == "done":
                break
            time.sleep(0.1)
        check("批量进度轮询到达 done", info.get("status") == "done"
              and info.get("done") == 2 and info.get("total") == 2)
        st, body = get(base, f"/api/batch/result?job={job_id}")
        zip_bytes = body if st == 200 else b""
        check("批量 result 返回 zip", st == 200 and zip_bytes[:2] == b"PK")
        if zip_bytes:
            names = zipfile.ZipFile(io.BytesIO(zip_bytes)).namelist()
            check("zip 内含已排版文档",
                  any(n.startswith("已排版_") and n.endswith(".docx") for n in names),
                  " | ".join(names))
            check("zip 内含逐篇报告",
                  any(n.startswith("报告_") and n.endswith(".md") for n in names))
            check("zip 内含汇总报告", "批量排版报告.txt" in names)
            report = zipfile.ZipFile(io.BytesIO(zip_bytes)).read("批量排版报告.txt").decode("utf-8")
            check("汇总报告统计正确", "成功 2 篇" in report and "失败 0 篇" in report)

    # 5) 批量上限与缺文件
    many = [("drafts", f"f{i}.docx", draft) for i in range(21)]
    st, body = post(base, "/api/batch", many)
    check("批量超过 20 篇报 400", st == 400)
    st, body = post(base, "/api/batch", [])
    check("批量缺草稿报 400", st == 400)
    st, body = get(base, "/api/batch/result?job=nonexistent")
    check("不存在的任务报 404", st == 404)

    server.shutdown()
    server.server_close()

    failed = sum(1 for _, ok in RESULTS if not ok)
    print(f"\nwebapi_test: {len(RESULTS) - failed}/{len(RESULTS)} 项通过")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
