"""文档结构识别 —— 把一篇杂乱 docx 划分成：封面/摘要/目录/正文章节/参考文献/致谢。"""
from __future__ import annotations

import re
from typing import List, Optional, Tuple

from docx import Document
from docx.oxml.ns import qn

from .rules import DocumentRules, HeadingRule


class Region:
    """文档中的一个区域（封面/摘要/正文...），记录起止元素索引"""
    def __init__(self, kind: str, start: int, end: int):
        self.kind = kind          # cover / summary / toc / body / references / acknowledgment / other
        self.start = start        # 元素索引（含）
        self.end = end            # 元素索引（不含）


class ParagraphInfo:
    """一段文本的轻量描述"""
    def __init__(self, index: int, text: str, style_name: str,
                 font_size: Optional[float], bold: Optional[bool], alignment: Optional[str]):
        self.index = index
        self.text = text
        self.style_name = style_name
        self.font_size = font_size
        self.bold = bold
        self.alignment = alignment

    @property
    def stripped(self) -> str:
        return self.text.strip()


def collect_paragraphs(doc: Document) -> List[ParagraphInfo]:
    """收集文档全部段落信息（表格内段落暂时忽略）"""
    out = []
    for i, p in enumerate(doc.paragraphs):
        text = p.text or ""
        size = None
        bold = None
        for r in p.runs:
            if r.font.size:
                size = r.font.size.pt
                break
        for r in p.runs:
            if r.font.bold is not None:
                bold = r.font.bold
                break
        align = p.alignment
        align_str = str(align) if align is not None else None
        # p.style 在样式引用悬空时（WPS/LibreOffice 产物）会抛 KeyError —— 兜底
        try:
            style_name = p.style.name
        except (KeyError, AttributeError):
            style_name = ""
        out.append(ParagraphInfo(i, text, style_name, size, bold, align_str))
    return out


def _matches_any(text: str, titles: List[str]) -> bool:
    for t in titles:
        # 允许"目  录"这类中间多空格
        if re.sub(r"\s+", "", text) == re.sub(r"\s+", "", t):
            return True
    return False


# 标题文本长度上限：超过则视为正文段（防止 "2024.06 实习总结……" 这类编号正文误判）
MAX_HEADING_LEN = 60


def _looks_like_heading(p: ParagraphInfo, rules: DocumentRules) -> Optional[int]:
    """按 HeadingRule 的正则判断段落是否为某级标题，返回 level；不是返回 None"""
    text = p.stripped
    if not text or len(text) > MAX_HEADING_LEN:
        return None
    for level, rule in sorted(rules.headings.items()):
        for pat in rule.match_patterns:
            if re.match(pat, text):
                return level
    return None


def _is_toc_entry(text: str) -> bool:
    """判断是否为静态目录条目（含点线/制表符/多个空格 + 结尾页码）。"""
    t = text
    if not t:
        return False
    # 含连续空白（制表符或多空格，目录条目常见）
    has_gap = "\t" in t or "  " in t or "……" in t or "…" in t
    if has_gap and re.search(r"\d+\s*$", t):
        return True
    # 结尾页码但前面是大段点线
    if re.search(r"[.·…]{3,}\s*\d+\s*$", t):
        return True
    return False


def _detect_caption_type(text: str) -> Optional[str]:
    """检测段落是否为表格/图题 caption，返回 'table_caption' / 'figure_caption' / None。

    匹配模式：
    - 表 1-1, 表1.1, 表1.1.1, 表1, 表1-1 标题
    - 图 1-1, 图1.1, 图1.1.1, 图1, 图1-1 标题
    """
    t = text.strip()
    if not t:
        return None
    # 表题：以"表"开头，后跟可选空格、数字编号，再接空格/全角空格/逗号/冒号/文末
    if re.match(r'^表\s*\d+(?:[-.]\d+)*(?:\s|　|，|：|:|$)', t):
        return "table_caption"
    # 图题：以"图"开头，后跟可选空格、数字编号
    if re.match(r'^图\s*\d+(?:[-.]\d+)*(?:\s|　|，|：|:|$)', t):
        return "figure_caption"
    return None


_FORMULA_NUM_RE = re.compile(r'[（(]\s*\d+\s*[-.]\s*\d+\s*[)）]\s*$')
# 数学信号：出现在编号之前的段落主体里，才认定是公式段（避免"（见图3-1）"误判）
_MATH_SIGNAL_RE = re.compile(r'[=≈≡≤≥≠]|[×÷±∑∫√∞∏Δ→←↑↓]')


def _detect_formula_number(text: str) -> Optional[str]:
    """检测段落是否为带编号的公式段，返回编号字符串（如 "3-1"），否则 None。

    保守策略：段落结尾须有 (N-N)/(N.N) 形式的编号，且编号之前的主体包含
    数学信号（等号/约等号/积分/求和/根号/箭头等），避免把普通正文里的
    "（见图3-1）"、"（第3-1条）" 这类引用误判为公式。
    """
    t = text.strip()
    if not t:
        return None
    m = _FORMULA_NUM_RE.search(t)
    if not m:
        return None
    body = t[:m.start()]
    if len(body) < 2:
        return None
    if not _MATH_SIGNAL_RE.search(body):
        return None
    return re.sub(r'[（()）\s]', '', m.group(0))


def _region_end(paras: List[ParagraphInfo], start: int, rules: DocumentRules,
                candidates: List[Optional[int]], kind: str) -> int:
    """计算区域结束索引（不含）：
    - 取候选边界（ref/ack/n 等）的最小值；
    - 若区域内出现标题正则命中段，用其截断（正文起点）。
    kind='toc' 时跳过静态目录条目，避免把目录项误当标题提前截断。
    """
    n = len(paras)
    end = min((c for c in candidates if c is not None), default=n)
    for p in paras:
        if not (start <= p.index < end):
            continue
        if kind == "toc" and _is_toc_entry(p.stripped):
            continue
        if _looks_like_heading(p, rules) is not None:
            end = min(end, p.index)
            break
    return end


def detect_cover_end(paras: List[ParagraphInfo], max_paras: int = 8) -> int:
    """无结构标记时，启发式识别开头封面：连续居中/大字段落。

    只有开头就呈现封面特征才认定有封面；返回封面区结束索引（不含）。
    封面特征：居中 或 字号≥14pt 或 空行；一旦出现普通正文段即停。
    """
    end = 0
    for p in paras[:max_paras]:
        if not p.text.strip():
            end = p.index + 1
            continue
        is_center = p.alignment is not None and "CENTER" in p.alignment
        is_big = (p.font_size or 0) >= 14
        if is_center or is_big:
            end = p.index + 1
        else:
            break
    return end


def detect_regions(doc: Document, rules: DocumentRules) -> Tuple[List[Region], List[ParagraphInfo]]:
    """把文档元素序列划分为区域，返回 (区域列表, 段落信息列表)。

    区域顺序假定：封面 → 摘要 → 目录 → 正文(含参考文献/致谢在尾部)。
    正文内再细分：body / references / acknowledgment。
    核心安全原则：区域结束边界优先用"区域内第一个标题"截断，
    避免因缺失标记而把正文整段吞进 summary/toc 区（排版静默失效）。
    """
    paras = collect_paragraphs(doc)
    n = len(paras)
    if n == 0:
        return [], paras

    summary_idx = next((p.index for p in paras if _matches_any(p.stripped, rules.summary_titles)), None)
    toc_idx = next((p.index for p in paras if _matches_any(p.stripped, rules.toc_titles)), None)
    ref_idx = next((p.index for p in paras if _matches_any(p.stripped, rules.reference_titles)), None)
    ack_idx = next((p.index for p in paras if _matches_any(p.stripped, rules.acknowledgment_titles)), None)

    regions: List[Region] = []
    cursor = 0

    def add(kind, start, end):
        if start < end:
            regions.append(Region(kind, start, end))

    # ---- 封面 ----
    structure_markers = [i for i in (summary_idx, toc_idx, ref_idx, ack_idx) if i is not None]
    first_boundary = min(structure_markers) if structure_markers else None
    if first_boundary is not None and first_boundary > 0:
        add("cover", cursor, first_boundary)
        cursor = first_boundary
    elif first_boundary is None:
        # 无任何结构标记 → 启发式封面（开头居中/大字段）
        cover_end = detect_cover_end(paras)
        if cover_end > 0:
            add("cover", cursor, cover_end)
            cursor = cover_end

    # ---- 摘要区：摘要标题 → 摘要后第一个标题/下一个标记 ----
    if summary_idx is not None:
        end = _region_end(paras, summary_idx + 1, rules,
                          candidates=[toc_idx, ref_idx, ack_idx, n], kind="summary")
        add("summary", summary_idx, end)
        cursor = max(cursor, end)

    # ---- 目录区：目录标题 → 目录后第一个标题/下一个标记 ----
    if toc_idx is not None:
        end = _region_end(paras, toc_idx + 1, rules,
                          candidates=[ref_idx, ack_idx, n], kind="toc")
        if toc_idx >= cursor:
            add("toc", toc_idx, end)
            cursor = max(cursor, end)

    # ---- 正文主体：从 cursor 到第一个参考文献/致谢 ----
    body_end = ref_idx if ref_idx is not None else ack_idx if ack_idx is not None else n
    if body_end > cursor:
        add("body", cursor, body_end)
        cursor = max(cursor, body_end)

    if ref_idx is not None:
        end = ack_idx if ack_idx is not None else n
        add("references", ref_idx, end)
        cursor = max(cursor, end)

    if ack_idx is not None and ack_idx >= cursor:
        add("acknowledgment", ack_idx, n)
        cursor = n

    if cursor < n:
        add("other", cursor, n)

    return regions, paras


def heading_level_of(p: ParagraphInfo, rules: DocumentRules) -> Optional[int]:
    """综合判断段落是否为标题及其级别：先正则，再样式名（Heading 1-9 / 标题 1-9 / 自定义）"""
    lvl = _looks_like_heading(p, rules)
    if lvl is not None:
        return lvl
    # 兼容英文 "Heading 1"、中文 "标题 1"、"标题1" 及大小写变体
    m = re.match(r"(?:heading|标题)\s*(\d)", p.style_name, re.IGNORECASE)
    if m:
        return int(m.group(1))
    return None
