"""真实乱格式草稿端到端测试 —— 模拟"学生乱草稿 + 学校模板"真实场景。

流程：
  1. 取真实模板内容（东南大学），确定性破坏所有段落格式
     （字号→14、行距→1.0、字体→仿宋、去缩进、标题去加粗/去大纲级别）
     ——只改格式，不改任何文本。
  2. 用 extract_rules(真实模板) 提取规则，对"破坏版"排版。
  3. 断言：
     a. 内容零改动（硬差异为空）——文本从破坏到恢复一字未变
     b. 正文段格式恢复（字体=模板正文、首行缩进 2 字符）
     c. 标题段恢复（黑体 + 大纲级别）

运行：python tests/real_draft_test.py
"""
from __future__ import annotations

import shutil
import sys
from pathlib import Path

# 中文 Windows 控制台默认 GBK，✅/❌ 等字符直接 print 会崩（UnicodeEncodeError）
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001 —— 部分环境无 reconfigure
    pass

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Pt  # noqa: E402

from src.formatter import format_document  # noqa: E402
from src.rules import default_rules  # noqa: E402
from src.structure import detect_regions  # noqa: E402
from src.template_parser import extract_rules  # noqa: E402
from src.verify import compare, snapshot  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
TMP = ROOT / "tests" / "tmp"
TMP.mkdir(exist_ok=True)
REAL = ROOT / "samples" / "real_templates" / "seu_bachelor.docx"

PASS: list[str] = []
FAIL: list[str] = []


def check(name: str, cond: bool, detail: str = ""):
    if cond:
        PASS.append(name)
        print(f"  ✅ {name}")
    else:
        FAIL.append(name)
        print(f"  ❌ {name}  {detail}")


def corrupt_format(doc: Document) -> int:
    """确定性破坏全部段落格式（只改格式不改文本），返回被破坏的段落数。"""
    n = 0
    for p in doc.paragraphs:
        if not p.text.strip():
            continue
        # run 级：统一 14pt 仿宋，去加粗
        for r in p.runs:
            r.font.size = Pt(14)
            r.font.name = "仿宋"
            r.font.bold = False
            rPr = r._element.get_or_add_rPr()
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                from docx.oxml import OxmlElement
                rFonts = OxmlElement("w:rFonts")
                rPr.append(rFonts)
            rFonts.set(qn("w:eastAsia"), "仿宋")
        # 段落级：行距 1.0、无缩进、去大纲级别
        pf = p.paragraph_format
        pf.line_spacing = 1.0
        pPr = p._element.get_or_add_pPr()
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            for a in (qn("w:firstLine"), qn("w:firstLineChars")):
                if ind.get(a) is not None:
                    del ind.attrib[a]
        for old in pPr.findall(qn("w:outlineLvl")):
            pPr.remove(old)
        n += 1
    return n


def main() -> int:
    if not REAL.exists():
        print("缺少真实模板，先运行下载或保留 samples/real_templates/")
        return 1

    # 1. 生成"破坏版"草稿（真实内容 + 乱格式）
    draft_path = TMP / "seu_corrupted.docx"
    shutil.copy(REAL, draft_path)
    doc = Document(draft_path)
    before_clean = snapshot(doc)          # 干净版快照
    corrupted = corrupt_format(doc)
    doc.save(draft_path)
    print(f"已生成破坏版草稿：{corrupted} 段被破坏格式（内容未动）")

    before_corrupt = snapshot(Document(draft_path))
    check("破坏只改格式未改文本（干净↔破坏 硬差异空）",
          compare(before_clean, before_corrupt)[0] == [],
          str(compare(before_clean, before_corrupt)[0])[:200])

    # 2. 提取真实模板规则 + 排版破坏版
    rules = extract_rules(str(REAL), target_rules=default_rules())
    doc2 = Document(draft_path)
    regions, _ = detect_regions(doc2, rules)
    result = format_document(doc2, rules, regions)
    doc2.save(TMP / "seu_repaired.docx")

    # 3. 断言
    after = snapshot(doc2)
    hard, soft = compare(before_corrupt, after)
    check("排版后内容零改动（破坏版↔恢复版 硬差异空）", not hard, str(hard)[:200])

    bt = rules.body_text
    h1 = rules.headings.get(1)
    # 找一个正文段（非空、非标题）和 一级标题段
    doc3 = Document(TMP / "seu_repaired.docx")
    body_para = None
    h1_para = None
    for p in doc3.paragraphs:
        if not p.text.strip():
            continue
        r = p.runs[0] if p.runs else None
        if r is None:
            continue
        rPr = r._element.rPr
        east = None
        if rPr is not None:
            rf = rPr.find(qn("w:rFonts"))
            east = rf.get(qn("w:eastAsia")) if rf is not None else None
        size = r.font.size.pt if r.font.size else None
        ol = None
        pPr = p._element.pPr
        if pPr is not None:
            o = pPr.find(qn("w:outlineLvl"))
            ol = o.get(qn("w:val")) if o is not None else None
        flc = None
        if pPr is not None:
            ind = pPr.find(qn("w:ind"))
            flc = ind.get(qn("w:firstLineChars")) if ind is not None else None
        if ol == "0" and h1_para is None:
            h1_para = (east, size, p.text[:20])
        elif ol is None and flc is not None and body_para is None and len(p.text) > 10:
            body_para = (east, size, flc, p.text[:20])

    if body_para is None:
        check("找到恢复后的正文段", False, "未找到带首行缩进的正文段")
    else:
        east, size, flc, _ = body_para
        check(f"正文中文字体恢复（{bt.font_name}）", east == bt.font_name, f"实际={east}")
        check(f"正文字号恢复（{bt.font_size_pt}pt）", abs((size or 0) - (bt.font_size_pt or 0)) < 0.5,
              f"实际={size}")
        check("正文首行缩进 2 字符恢复", flc == "200", f"实际={flc}")

    if h1_para is None:
        check("找到恢复后的一级标题段", False, "未找到大纲级别为 0 的标题")
    else:
        east, size, _ = h1_para
        check(f"一级标题中文字体恢复（{h1.text_style.font_name}）", east == h1.text_style.font_name,
              f"实际={east}")

    print()
    print(f"真实乱格式草稿测试：{len(PASS)} 通过 / {len(FAIL)} 失败")
    if FAIL:
        print("失败项：", "；".join(FAIL))
        return 1
    print("全部通过 ✅")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
