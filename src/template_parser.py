"""模板解析 —— 从学校给的空白模板 docx 中提取格式规则。

策略：
1. 页面设置（纸张、页边距、页眉页脚距离）直接读取。
2. 段落样式：按样式名（Heading 1-9 / 标题 1-9 / Normal）和文本特征
   （"第X章"、"1.1" 编号）匹配到对应标题层级，提取字体字号等。
3. 正文样式取 Normal 样式。
"""
from __future__ import annotations

import re
from typing import Optional

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from .rules import DocumentRules, HeadingRule, PageRule, SectionRule, TextStyle


def _font_name(run_font, east: bool):
    rPr = run_font._element if hasattr(run_font, "_element") else None
    if rPr is None:
        return None
    from docx.oxml.ns import qn
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        return None
    key = qn("w:eastAsia") if east else qn("w:ascii")
    return rFonts.get(key)


def _style_of_run(run) -> TextStyle:
    ts = TextStyle()
    if run.font.size is not None:
        ts.font_size_pt = run.font.size.pt
    if run.font.bold is not None:
        ts.bold = run.font.bold
    if run.font.italic is not None:
        ts.italic = run.font.italic
    east = _font_name(run.font, True)
    ascii_ = _font_name(run.font, False)
    if east:
        ts.font_name = east
    if ascii_ and ascii_ != east:
        ts.font_name_ascii = ascii_
    elif ascii_:
        ts.font_name_ascii = ascii_
    return ts


def _para_style(p) -> TextStyle:
    ts = TextStyle()
    pf = p.paragraph_format
    if pf.line_spacing is not None:
        from docx.shared import Length
        if isinstance(pf.line_spacing, Length):
            ts.line_spacing_pt = pf.line_spacing.pt
        else:
            ts.line_spacing = pf.line_spacing
    if pf.space_before is not None:
        ts.space_before_pt = pf.space_before.pt
    if pf.space_after is not None:
        ts.space_after_pt = pf.space_after.pt
    if pf.first_line_indent is not None:
        # 首行缩进（磅）→ 粗略换算成字符（按正文字号）
        ts.first_line_indent_chars = pf.first_line_indent.pt / 12.0
    if p.alignment is not None:
        ts.alignment = {
            WD_ALIGN_PARAGRAPH.LEFT: "left",
            WD_ALIGN_PARAGRAPH.CENTER: "center",
            WD_ALIGN_PARAGRAPH.RIGHT: "right",
            WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
        }.get(p.alignment)
    return ts


_CN_CHAPTER = r"第[一二三四五六七八九十百]+章"


def extract_rules(template_path: Optional[str] = None,
                  target_rules: Optional[DocumentRules] = None,
                  source_doc: Optional[Document] = None) -> DocumentRules:
    """从模板 docx 提取 DocumentRules；target_rules 提供未提取到的默认值。

    参数二选一：
      template_path —— 模板文件路径（CLI 用）
      source_doc    —— 已加载的 Document 对象（Web UI 内存排版用）
    """
    if source_doc is not None:
        doc = source_doc
    else:
        doc = Document(template_path)
    base = target_rules or DocumentRules()
    rules = DocumentRules(
        page=base.page, body_text=base.body_text,
        headings={}, sections=list(base.sections),
        generate_toc=base.generate_toc, toc_depth=base.toc_depth,
        summary_titles=list(base.summary_titles), toc_titles=list(base.toc_titles),
        reference_titles=list(base.reference_titles), acknowledgment_titles=list(base.acknowledgment_titles),
        body_first_line_indent=base.body_first_line_indent,
    )

    # 1. 页面设置（取第一节）
    s = doc.sections[0] if doc.sections else None
    if s is not None:
        rules.page = PageRule(
            page_width_mm=round(s.page_width.mm, 1),
            page_height_mm=round(s.page_height.mm, 1),
            margin_top_mm=round(s.top_margin.mm, 1),
            margin_bottom_mm=round(s.bottom_margin.mm, 1),
            margin_left_mm=round(s.left_margin.mm, 1),
            margin_right_mm=round(s.right_margin.mm, 1),
            header_distance_mm=round(s.header_distance.mm, 1) if s.header_distance else None,
            footer_distance_mm=round(s.footer_distance.mm, 1) if s.footer_distance else None,
        )

    # 2. 遍历段落，按特征收集各层级标题样式
    found = {}  # level -> (TextStyle, count)
    body_candidates = []

    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        para_ts = _para_style(p)
        run_ts = None
        if p.runs:
            run_ts = _style_of_run(p.runs[0])
        ts = TextStyle()
        if para_ts:
            ts = para_ts
        if run_ts:
            ts = ts.merge(run_ts) if run_ts else ts

        # 标题特征：样式名（兼容中英文）或编号
        try:
            style_name = p.style.name
        except (KeyError, AttributeError):
            style_name = ""
        lvl = None
        sm = re.match(r"(?:heading|标题)\s*(\d)", style_name, re.IGNORECASE)
        if sm:
            lvl = int(sm.group(1))
        elif (re.match(_CN_CHAPTER, text) or re.match(r"^第\d+章", text)
              or re.match(r"^第[一二三四五六七八九十百]+部分", text)
              or re.match(r"^[一二三四五六七八九十]+、", text)
              or re.match(r"^[1-9]\s", text)):
            lvl = 1
        elif re.match(r"^\d+\.\d+(?!\.\d)", text) or re.match(r"^[（(][一二三四五六七八九十]+[）)]", text):
            lvl = 2
        elif re.match(r"^\d+\.\d+\.\d+", text):
            lvl = 3

        if lvl is not None:
            if lvl not in found:
                found[lvl] = (ts, 0)
            else:
                # 保留第一个同级标题的样式（后续标题可能有个别特殊格式）
                ts0, cnt = found[lvl]
                found[lvl] = (ts0, cnt + 1)
        else:
            # 排除封面/大标题类段落（居中 或 字号≥14pt），避免污染正文样式统计
            if ts.alignment == "center" or (ts.font_size_pt or 0) >= 14:
                continue
            body_candidates.append(ts)

    # 3. 正文样式：取 Normal 样式或出现最多的候选
    normal = None
    try:
        normal = doc.styles["Normal"]
    except KeyError:
        pass
    body_ts = TextStyle()
    if normal is not None:
        nf = normal.font
        if nf.size is not None:
            body_ts.font_size_pt = nf.size.pt
        # 中文字体在 eastAsia 槽，西文字体在 ascii 槽——分开读取，避免把
        # "Times New Roman"（西文槽）误填进中文字体槽
        rPr = normal._element.find(qn("w:rPr"))
        rFonts = rPr.find(qn("w:rFonts")) if rPr is not None else None
        if rFonts is not None:
            east = rFonts.get(qn("w:eastAsia"))
            ascii_ = rFonts.get(qn("w:ascii"))
            if east:
                body_ts.font_name = east
            if ascii_:
                body_ts.font_name_ascii = ascii_
    if body_candidates and body_ts.font_size_pt is None:
        # 众数
        from collections import Counter
        sizes = Counter(ts.font_size_pt for ts in body_candidates if ts.font_size_pt)
        if sizes:
            body_ts.font_size_pt = sizes.most_common(1)[0][0]
    if body_candidates:
        # 行距等取最常见的段落属性
        from collections import Counter
        ls = Counter(ts.line_spacing for ts in body_candidates if ts.line_spacing)
        if ls:
            body_ts.line_spacing = ls.most_common(1)[0][0]
        al = Counter(ts.alignment for ts in body_candidates if ts.alignment)
        if al:
            body_ts.alignment = al.most_common(1)[0][0]
    if body_ts.font_size_pt is None:
        body_ts.font_size_pt = 12.0
    if body_ts.font_name is None:
        body_ts.font_name = "宋体"
    # 提取值覆盖默认，未提取到的字段保留默认（如行距 1.5）
    rules.body_text = base.body_text.merge(body_ts)

    # 4. 组装标题规则（未在模板中找到的层级，回退默认）
    defaults = {lvl: hr for lvl, hr in base.headings.items()}
    for lvl in sorted(found):
        ts, _ = found[lvl]
        hr = defaults.get(lvl, HeadingRule(level=lvl))
        hr = HeadingRule(
            level=lvl,
            match_patterns=list(hr.match_patterns),
            text_style=ts.merge(hr.text_style) if ts else hr.text_style,
        )
        rules.headings[lvl] = hr
    for lvl, hr in defaults.items():
        if lvl not in rules.headings:
            rules.headings[lvl] = hr

    return rules
