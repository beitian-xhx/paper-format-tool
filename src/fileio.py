"""文件类型嗅探与多格式识别适配。

设计原则：能原生读取的格式就原生读取（识别适配），只有无法可靠原生解析的
二进制格式（老式 .doc）才借助本机 Word/WPS 转换。

支持的草稿格式：
- docx        直接解析（ZIP+XML）
- txt / md    文本解码 → 构建文档
- html        网页"另存"产物：提取可见正文 → 构建文档（不再直接拒绝）
- rtf         文本标记：提取正文 → 构建文档
- .doc        老式二进制：优先本机 Word/WPS COM 自动转换；失败引导另存
- 加密 docx / xls / ppt / pdf 等：按魔数精确识别并给出可操作的提示
"""
from __future__ import annotations

import html.parser
import io
import re
import zipfile
from pathlib import Path
from typing import Optional

from docx import Document

# 提示语模板（面向用户）
KIND_MESSAGES = {
    "encrypted_docx": "检测到加密文档（有密码保护）。请先用 Word/WPS 打开并解除密码，"
                      "再另存为 .docx 后处理。",
    "doc": "检测到老式 .doc 文件（Word 97-2003 二进制格式）。"
           "请先用 Word/WPS 打开并“另存为” .docx 再处理。",
    "xls": "检测到 Excel 老格式文件（.xls），不是 Word 文档。",
    "xlsx": "检测到 Excel 文件（.xlsx），不是 Word 文档。",
    "ppt": "检测到 PowerPoint 老格式文件（.ppt），不是 Word 文档。",
    "pptx": "检测到 PowerPoint 文件（.pptx），不是 Word 文档。",
    "rtf": "检测到 RTF 文件，但未能从中提取到正文。请用 Word/WPS 打开后“另存为” .docx 再处理。",
    "html": "检测到网页文件（HTML，常见于网站“另存网页”后改名成 docx），"
            "但其中没有可提取的正文。请用 Word 打开后“另存为” .docx，或直接提供 txt 草稿。",
    "pdf": "检测到 PDF 文件。PDF 是已排版好的版式文档，无法自动重排。"
           "请提供 docx/txt 草稿。",
    "bad_zip": "文件是损坏的 ZIP/docx（结构损坏或下载不完整），请重新下载或另存为 .docx。",
    "zip_other": "检测到压缩包（ZIP），但不是 Word 文档，请直接提供 docx/txt 草稿。",
    "ole": "检测到老式 Office 二进制文件，请先用 Word/WPS 打开并“另存为” .docx 再处理。",
    "unknown": "无法识别的文件类型。请提供 .docx / .txt / .md 草稿。",
}


def sniff_document_type(data: bytes) -> str:
    """识别字节流的真实文档类型。

    返回：docx | txt | doc | encrypted_docx | xls | xlsx | ppt | pptx
          | rtf | html | pdf | bad_zip | zip_other | ole | unknown
    """
    if data[:2] == b"PK":
        return _sniff_zip(data)
    if data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return _sniff_ole(data)
    if data[:5] == b"{\\rtf":
        return "rtf"
    if data[:4] == b"%PDF":
        return "pdf"
    head = data[:4096].lower()
    if b"<!doctype html" in head or (b"<html" in head and b"<body" in head):
        return "html"
    text = decode_text(data[:4096])
    if text is not None and _looks_like_text(text):
        return "txt"
    return "unknown"


def _sniff_zip(data: bytes) -> str:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            names = zf.namelist()
    except zipfile.BadZipFile:
        return "bad_zip"
    if "EncryptedPackage" in names:
        return "encrypted_docx"
    if "word/document.xml" in names:
        return "docx"
    if "xl/workbook.xml" in names:
        return "xlsx"
    if "ppt/presentation.xml" in names:
        return "pptx"
    return "zip_other"


def _sniff_ole(data: bytes) -> str:
    # OLE2 复合文档的流名是 UTF-16LE 编码（如 "WordDocument" 存为 W\0o\0r\0d\0...）
    low = data[: 512 * 1024]  # 前 512KB 足够找到关键流名
    low16 = low.decode("utf-16-le", errors="ignore")
    if "EncryptedPackage" in low16:
        return "encrypted_docx"
    if "WordDocument" in low16:
        return "doc"
    if "Workbook" in low16:
        return "xls"
    if "PowerPoint" in low16:
        return "ppt"
    return "ole"


def decode_text(data: bytes) -> Optional[str]:
    """按 BOM / UTF-8 / GBK 顺序解码文本，失败返回 None。"""
    if data.startswith(b"\xef\xbb\xbf"):
        try:
            return data[3:].decode("utf-8")
        except UnicodeDecodeError:
            pass
    if data.startswith(b"\xff\xfe"):
        try:
            return data.decode("utf-16-le")
        except UnicodeDecodeError:
            pass
    if data.startswith(b"\xfe\xff"):
        try:
            return data.decode("utf-16-be")
        except UnicodeDecodeError:
            pass
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        pass
    try:
        return data.decode("gbk")
    except UnicodeDecodeError:
        return None


def _looks_like_text(s: str) -> bool:
    if not s:
        return False
    printable = sum(1 for ch in s if ch.isprintable() or ch in "\r\n\t")
    return printable / len(s) > 0.9


# ---------------- html / rtf 原生文本提取 ----------------

class _HtmlTextExtractor(html.parser.HTMLParser):
    """提取 HTML 可见正文：跳过 script/style，块级标签补换行。"""

    _BLOCK_TAGS = {"p", "div", "br", "tr", "li", "h1", "h2", "h3", "h4", "td", "table"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self.skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style", "title"):
            self.skip += 1
        if self.skip == 0 and tag in self._BLOCK_TAGS:
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in ("script", "style", "title") and self.skip > 0:
            self.skip -= 1
        if self.skip == 0 and tag in self._BLOCK_TAGS:
            self.parts.append("\n")

    def handle_data(self, data):
        if self.skip == 0:
            self.parts.append(data)


def html_to_text(data: bytes) -> str:
    """HTML → 纯文本（尽力而为；乱码/无正文时返回空串）。"""
    text = decode_text(data)
    if text is None:
        return ""
    p = _HtmlTextExtractor()
    try:
        p.feed(text)
    except Exception:  # noqa: BLE001 —— 解析异常就当作提取失败
        return ""
    out = re.sub(r"[ \t\u3000]+", " ", "".join(p.parts))
    out = re.sub(r"\n\s*\n+", "\n", out)
    return out.strip()


def rtf_to_text(data: bytes) -> str:
    """RTF → 纯文本（尽力而为）。

    支持 Word 常见的 \\uNNNN? unicode 转义（中文）与直写文本；
    \\'xx 八位转义依赖 codepage，按 \\ansicpg936/134 声明用 GBK 解码；
    复杂对象（表格/图片）中的文本尽力提取，失败返回空串。
    """
    text = decode_text(data)
    if text is None:
        return ""
    out: list[str] = []
    pending: list[int] = []  # 待 flush 的 \'xx 字节（按 codepage 解码）

    def flush_pending():
        if pending:
            try:
                out.append(bytes(pending).decode(codepage, errors="ignore"))
            except Exception:  # noqa: BLE001
                pass
            pending.clear()

    codepage = "gbk" if ("\\ansicpg936" in text or "\\ansicpg134" in text) else "latin-1"
    i, n = 0, len(text)
    while i < n:
        c = text[i]
        if c == "\\" and i + 1 < n:
            nxt = text[i + 1]
            m = re.match(r"\\u(-?\d+)", text[i:])
            if m:
                flush_pending()
                out.append(chr(int(m.group(1)) & 0xFFFF))
                i += len(m.group(0))
                if i < n and text[i] == "?":
                    i += 1
                continue
            if nxt == "'" and i + 4 <= n:
                try:
                    pending.append(int(text[i + 2:i + 4], 16))
                except ValueError:
                    pass
                i += 4
                continue
            flush_pending()
            if nxt.isalpha():
                m = re.match(r"\\[a-zA-Z]+-?\d* ?", text[i:])
                i += len(m.group(0)) if m else 2
                continue
            if nxt in "\\{}":
                out.append(nxt)
                i += 2
                continue
            i += 2
            continue
        flush_pending()
        if c in "{}":
            i += 1
            continue
        out.append(c)
        i += 1
    flush_pending()
    result = re.sub(r"[ \t\u3000]+", " ", "".join(out))
    return result.strip()


# ---------------- txt / markdown 转 docx ----------------

_MD_HEADING = re.compile(r"^(#{1,3})\s+(.*)$")
_INLINE_MD = re.compile(r"[*_`~]+")
# 常见"纯文本标题"模式：第1章 / 第一章 / 1.1 / （一）等（结构识别另有启发式，这里只做友好段落标记）
_TXT_HEADING = re.compile(
    r"^(第[一二三四五六七八九十百0-9]+[章节篇]|"
    r"\d+(?:\.\d+){0,2}\s*[、.．\s]|"
    r"[（(][一二三四五六七八九十]+[)）]\s*)")

_NUMBERED_HEADING_STYLES = ["Heading 1", "Heading 2", "Heading 3", "标题 1", "标题 2", "标题 3"]


def text_to_docx(text: str) -> Document:
    """把纯文本/markdown 构建成 python-docx 文档（后续走同一排版管线）。

    - markdown 的 # / ## / ### 标题 → 1/2/3 级标题
    - 纯文本的"第X章 / 1.1 / （一）"行 → 按模式粗略标 1/2/3 级标题
    - 其余非空行 → 正文段
    结构识别与排版规则随后照常生效，标题样式最终由模板规则决定。
    """
    doc = Document()
    for raw in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = raw.rstrip()
        if not line.strip():
            continue
        content = _INLINE_MD.sub("", line).strip()
        if not content:
            continue
        m = _MD_HEADING.match(line)
        if m:
            doc.add_heading(content, level=min(len(m.group(1)), 3))
            continue
        tm = _TXT_HEADING.match(content)
        if tm:
            dash = content[len(tm.group(0)):].lstrip(" .:：-")
            text_body = f"{tm.group(0).strip()} {dash}".strip()
            if tm.group(1).startswith("第"):
                doc.add_heading(text_body, level=1)
            elif re.match(r"^\d+\.\d+", tm.group(1)):
                doc.add_heading(text_body, level=2)
            elif re.match(r"^[（(]", tm.group(1)):
                doc.add_heading(text_body, level=3)
            else:
                doc.add_heading(text_body, level=1)
            continue
        doc.add_paragraph(content)
    return doc


def doc_to_docx_bytes(data: bytes) -> Optional[bytes]:
    """老式 .doc → docx 字节（尽力而为，用本机 Word/WPS COM 转换）。

    转换失败返回 None（不抛异常，由调用方给引导提示）。
    仅在临时目录操作，不触碰原文件。
    """
    import subprocess
    import tempfile

    tmp_dir = tempfile.mkdtemp(prefix="pf_doc_")
    src = Path(tmp_dir) / "draft.doc"
    dst = Path(tmp_dir) / "draft_out.docx"
    try:
        src.write_bytes(data)
        code = _run_com_converter(src, dst)
        if (code != 0 or not dst.exists()) and code != -1:
            # COM 实例竞争（残留 Word 未退出）时重试一次
            time.sleep(1.0)
            code = _run_com_converter(src, dst)
        if code != 0 or not dst.exists():
            return None
        return dst.read_bytes()
    finally:
        import shutil
        shutil.rmtree(tmp_dir, ignore_errors=True)


def _run_com_converter(src: Path, dst: Path) -> int:
    """在子进程里跑 Word/WPS COM 转换，避免 COM 挂起拖垮主进程。

    返回子进程退出码（0 = 成功）。子进程内失败写回非零码。
    """
    import os
    import subprocess
    import sys
    import time

    script = (
        "import sys\n"
        "try:\n"
        "    import win32com.client as wc\n"
        "except Exception as e:\n"
        "    print('no win32com', e, file=sys.stderr); sys.exit(2)\n"
        "app = None\n"
        "doc = None\n"
        "try:\n"
        "    for progid in ('Word.Application', 'KWPS.Application', 'wps.Application'):\n"
        "        try:\n"
        "            # DispatchEx 强制新建独立实例，避免 attach 到残留的 Word 进程\n"
        "            app = wc.DispatchEx(progid)\n"
        "            break\n"
        "        except Exception:\n"
        "            continue\n"
        "    if app is None:\n"
        "        print('no office app', file=sys.stderr); sys.exit(3)\n"
        "    try:\n"
        "        app.Visible = False\n"
        "        app.DisplayAlerts = 0\n"
        "    except Exception:\n"
        "        pass\n"
        "    doc = app.Documents.Open(str(sys.argv[1]), ReadOnly=True)\n"
        "    doc.SaveAs2(str(sys.argv[2]), FileFormat=16)  # 16 = docx\n"
        "    doc.Close(False)\n"
        "    doc = None\n"
        "    app.Quit()\n"
        "    sys.exit(0)\n"
        "except Exception as e:\n"
        "    print('convert failed', repr(e), file=sys.stderr)\n"
        "    try:\n"
        "        if doc is not None: doc.Close(False)\n"
        "    except Exception: pass\n"
        "    try:\n"
        "        if app is not None: app.Quit()\n"
        "    except Exception: pass\n"
        "    sys.exit(1)\n"
    )
    py = sys.executable
    # 转换可能要几秒（COM 启动 Word）；给 60s 上限
    try:
        r = subprocess.run(
            [py, "-c", script, str(src), str(dst)],
            capture_output=True, timeout=60,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        return r.returncode
    except subprocess.TimeoutExpired:
        return -1
    except Exception:
        return -2


def load_draft_bytes(data: bytes) -> Document:
    """按真实类型加载草稿 → Document。

    docx 直接解析；txt/md 转 docx；老式 .doc 尝试本机 Word/WPS 自动转换；
    其余类型抛 ValueError（面向用户的中文提示）。
    """
    kind = sniff_document_type(data)
    if kind == "docx":
        try:
            return Document(io.BytesIO(data))
        except Exception as e:  # noqa: BLE001
            raise ValueError(f"无法解析 docx 文件：{e}") from e
    if kind == "txt":
        text = decode_text(data)
        if text is None:
            raise ValueError("无法识别文本编码（支持 UTF-8 / GBK / UTF-16），请另存为 UTF-8 再试。")
        return text_to_docx(text)
    if kind in ("html", "rtf"):
        text = html_to_text(data) if kind == "html" else rtf_to_text(data)
        if not text:
            raise ValueError(KIND_MESSAGES[kind])
        return text_to_docx(text)
    if kind == "doc":
        converted = doc_to_docx_bytes(data)
        if converted is not None:
            try:
                doc = Document(io.BytesIO(converted))
            except Exception as e:  # noqa: BLE001
                raise ValueError(f"老式 .doc 转换后仍无法解析：{e}") from e
            # Word 容错性强，损坏/伪造的 .doc 可能被"修复"成近乎空白的文档
            # （实测甚至只有 1 个恢复占位符字符）→ 视为转换异常并拒绝
            text_len = sum(len(p.text.strip()) for p in doc.paragraphs)
            if text_len < 4:
                raise ValueError(
                    "检测到老式 .doc 文件，但转换后内容为空（文件可能损坏或不是真正的 Word 文档）。"
                    "请用 Word 打开确认内容正常，再“另存为” .docx 处理。")
            return doc
        raise ValueError(
            "检测到老式 .doc 文件，且本机自动转换失败（未检测到可用的 Word/WPS）。"
            "请先用 Word/WPS 打开并“另存为” .docx 再处理。")
    raise ValueError(KIND_MESSAGES.get(kind, KIND_MESSAGES["unknown"]))
