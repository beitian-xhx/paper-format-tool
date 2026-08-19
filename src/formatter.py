"""排版引擎 —— 把规则应用到草稿 docx，产出排版后文档与修改报告。"""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from typing import List, Optional

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from .rules import DocumentRules, HeadingRule, PageRule, SectionRule, TextStyle
from .structure import (Region, collect_paragraphs, heading_level_of,
                        _detect_caption_type, _detect_formula_number)


@dataclass
class Change:
    """一次排版修改记录"""
    kind: str          # page / section / paragraph / run / toc
    index: int
    target: str        # 定位描述（区域/段落文本/字段名）
    what: str          # 改了什么
    before: str = ""
    after: str = ""


@dataclass
class FormatResult:
    changes: List[Change] = field(default_factory=list)

    def add(self, kind, index, target, what, before="", after=""):
        self.changes.append(Change(kind, index, target, what, before, after))

    def markdown(self) -> str:
        lines = ["# 排版修改报告", ""]
        if not self.changes:
            lines.append("未做任何修改。")
            return "\n".join(lines)
        for c in self.changes:
            line = f"- **{c.kind}** #{c.index} `{c.target}`：{c.what}"
            if c.before:
                line += f"（原：{c.before[:40]}）"
            if c.after:
                line += f"（改：{c.after[:40]}）"
            lines.append(line)
        return "\n".join(lines)


def _set_run_font(run, ts: TextStyle):
    """设置 run 的字体（中文/西文/字号/加粗）"""
    if ts.font_size_pt is not None:
        run.font.size = Pt(ts.font_size_pt)
    if ts.bold is not None:
        run.font.bold = ts.bold
    if ts.italic is not None:
        run.font.italic = ts.italic
    # 中文字体需写 w:eastAsia
    rPr = run._element.get_or_add_rPr()
    if ts.font_name is not None:
        run.font.name = ts.font_name_ascii or ts.font_name
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        rFonts.set(qn("w:eastAsia"), ts.font_name)
        if ts.font_name_ascii:
            rFonts.set(qn("w:ascii"), ts.font_name_ascii)
            rFonts.set(qn("w:hAnsi"), ts.font_name_ascii)
            rFonts.set(qn("w:cs"), ts.font_name_ascii)
    elif ts.font_name_ascii is not None:
        run.font.name = ts.font_name_ascii
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        rFonts.set(qn("w:ascii"), ts.font_name_ascii)
        rFonts.set(qn("w:hAnsi"), ts.font_name_ascii)
        rFonts.set(qn("w:cs"), ts.font_name_ascii)


def _set_first_line_indent(p, chars: float):
    """用 Word 的字符单位（w:firstLineChars）设置首行缩进，随字号自动缩放。

    chars=0 时清除缩进；chars>0 时写入 firstLineChars（100 = 1 字符）。
    同时移除旧的磅值 firstLine，避免与字符单位冲突。
    """
    pPr = p._element.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    for attr in (qn("w:firstLine"), qn("w:firstLineChars")):
        if ind.get(attr) is not None:
            del ind.attrib[attr]
    if chars and chars > 0:
        ind.set(qn("w:firstLineChars"), str(int(round(chars * 100))))


def _set_paragraph(p, ts: TextStyle, clear_first_line: bool = False):
    """设置段落属性；clear_first_line 用于标题（取消首行缩进）"""
    pf = p.paragraph_format
    if ts.line_spacing_pt is not None:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(ts.line_spacing_pt)
    elif ts.line_spacing is not None:
        pf.line_spacing = ts.line_spacing
    if ts.space_before_pt is not None:
        pf.space_before = Pt(ts.space_before_pt)
    if ts.space_after_pt is not None:
        pf.space_after = Pt(ts.space_after_pt)
    if ts.first_line_indent_chars is not None:
        _set_first_line_indent(p, ts.first_line_indent_chars)
    elif clear_first_line:
        _set_first_line_indent(p, 0)
    if ts.left_indent_pt is not None:
        pf.left_indent = Pt(ts.left_indent_pt)
    if ts.right_indent_pt is not None:
        pf.right_indent = Pt(ts.right_indent_pt)
    if ts.alignment is not None:
        p.alignment = _align(ts.alignment)
    if ts.outline_level is not None:
        _set_outline_level(p, ts.outline_level)


def _align(name: str):
    """未知对齐值回退左对齐，避免外部规则崩溃"""
    return {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }.get(name, WD_ALIGN_PARAGRAPH.LEFT)


def _set_outline_level(p, level: int):
    """设置大纲级别（供导航/目录使用）"""
    pPr = p._element.get_or_add_pPr()
    # 先移除旧 outlineLvl
    for old in pPr.findall(qn("w:outlineLvl")):
        pPr.remove(old)
    ol = OxmlElement("w:outlineLvl")
    ol.set(qn("w:val"), str(level))
    pPr.append(ol)


def _paragraph_section_index(doc: Document, para_index: int) -> int:
    """返回第 para_index 个主体段落（doc.paragraphs 索引）所属的 section 索引。

    遍历 body 顶层元素：w:p 计数为段落索引，sectPr（含段落内 pPr/sectPr 节尾标记）
    计数为节索引。表格内的段落不计入 doc.paragraphs 索引，与 collect_paragraphs 一致。
    """
    p_count = 0
    sec_count = 0
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            if p_count == para_index:
                return sec_count
            p_count += 1
            pPr = el.find(qn("w:pPr"))
            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                sec_count += 1
        elif el.tag == qn("w:sectPr"):
            sec_count += 1
    return sec_count


def _apply_page_rule(section, pr: PageRule, result: FormatResult, index: int):
    if pr.page_width_mm is not None:
        section.page_width = Mm(pr.page_width_mm)
    if pr.page_height_mm is not None:
        section.page_height = Mm(pr.page_height_mm)
    if pr.margin_top_mm is not None:
        section.top_margin = Mm(pr.margin_top_mm)
    if pr.margin_bottom_mm is not None:
        section.bottom_margin = Mm(pr.margin_bottom_mm)
    if pr.margin_left_mm is not None:
        section.left_margin = Mm(pr.margin_left_mm)
    if pr.margin_right_mm is not None:
        section.right_margin = Mm(pr.margin_right_mm)
    if pr.header_distance_mm is not None:
        section.header_distance = Mm(pr.header_distance_mm)
    if pr.footer_distance_mm is not None:
        section.footer_distance = Mm(pr.footer_distance_mm)
    result.add("page", index, "页面设置", "应用页面规则")


def _set_header_text(section, text: str, center: bool) -> tuple:
    """设置页眉文本；返回 (是否成功, 说明)。

    安全模式：若页眉已存在非空内容且与目标不同，跳过覆盖并说明原因。
    """
    header = section.header
    existing = "".join(p.text for p in header.paragraphs).strip()
    if existing == text:
        # 文本相同就不重建 runs，避免销毁原有 PAGE 域/特殊格式
        return True, "页眉已是目标文本，未改动"
    if existing and existing != text:
        return False, f"页眉已有内容『{existing[:30]}』，已跳过覆盖（如需修改请手动编辑）"
    header.is_linked_to_previous = False
    header.paragraphs[0].text = text
    if center:
        header.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    return True, "ok"


def _add_page_number_field(paragraph, fmt: str):
    """在段落中插入 PAGE 域（页码），含 separate + 缓存结果文本，
    避免 Word/WPS 打开时域显示为空需手动 F9。"""
    for r in list(paragraph.runs):
        r._element.getparent().remove(r._element)
    run = paragraph.add_run()
    fldChar1 = OxmlElement("w:fldChar"); fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText"); instrText.set(qn("xml:space"), "preserve")
    instrText.text = " PAGE "
    fldChar2 = OxmlElement("w:fldChar"); fldChar2.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t"); t.text = "1"
    fldChar3 = OxmlElement("w:fldChar"); fldChar3.set(qn("w:fldCharType"), "end")
    run._element.append(fldChar1)
    run._element.append(instrText)
    run._element.append(fldChar2)
    run._element.append(t)
    run._element.append(fldChar3)


def _set_page_number_format(section, fmt: str):
    """设置页码数字格式"""
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:fmt"), fmt)


def _set_page_number_start(section, start: int):
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:start"), str(start))


def _toc_paragraph(after_p=None, before_p=None, doc: Document = None, depth: int = 3) -> object:
    """构造一个 TOC 域段落。优先 before_p（插到该段之前），其次 after_p（之后），
    都无则追加到文档末尾。"""
    from docx.text.paragraph import Paragraph
    if before_p is not None:
        new_p_el = OxmlElement("w:p")
        before_p._element.addprevious(new_p_el)
        p = Paragraph(new_p_el, before_p._parent)
    elif after_p is not None:
        new_p_el = OxmlElement("w:p")
        after_p._element.addnext(new_p_el)
        p = Paragraph(new_p_el, after_p._parent)
    else:
        p = doc.add_paragraph()
    run = p.add_run()
    fldChar1 = OxmlElement("w:fldChar"); fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText"); instrText.set(qn("xml:space"), "preserve")
    instrText.text = f' TOC \\o "1-{depth}" \\h \\z \\u '
    fldChar2 = OxmlElement("w:fldChar"); fldChar2.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t"); t.text = "（右键此处选择“更新域”以生成目录）"
    fldChar3 = OxmlElement("w:fldChar"); fldChar3.set(qn("w:fldCharType"), "end")
    run._element.append(fldChar1)
    run._element.append(instrText)
    run._element.append(fldChar2)
    run._element.append(t)
    run._element.append(fldChar3)
    return p


def _insert_toc(doc: Document, depth: int, regions: List[Region],
                result: FormatResult, remove_placeholder: bool = False):
    """在"目录"标题段后插入 TOC 域；无目录区时追加到文档末尾。

    remove_placeholder=True 时删除目录区内的原占位段落（有内容删除风险，
    默认 False——保留原文，仅插入目录域，改动最小）。
    """
    toc_reg = next((r for r in regions if r.kind == "toc"), None)
    if toc_reg is not None:
        anchor = doc.paragraphs[toc_reg.start]
        removed_n = 0
        if remove_placeholder:
            # 先按对象引用捕获占位段，再删除（避免插入后索引漂移）
            to_remove = [doc.paragraphs[i] for i in range(toc_reg.start + 1, toc_reg.end)]
            for p in to_remove:
                p._element.getparent().remove(p._element)
            removed_n = len(to_remove)
        _toc_paragraph(after_p=anchor, depth=depth)
        note = f"，删除 {removed_n} 个占位段落" if removed_n else "（原目录内容已保留）"
        result.add("toc", toc_reg.start, "目录", f"在目录标题后插入 TOC 域（深度 {depth}）{note}")
    else:
        # 无"目录"标题：插到正文区第一个段落之前（而非文档末尾），避免目录出现在最后几页
        anchor_para = None
        insert_label = "文档末尾"
        for r in regions:
            if r.kind in ("body", "references", "acknowledgment") and r.start < len(doc.paragraphs):
                anchor_para = doc.paragraphs[r.start]
                insert_label = f"{r.kind}区之前"
                break
        if anchor_para is not None:
            _toc_paragraph(before_p=anchor_para, depth=depth)
            result.add("toc", anchor_para._element.getparent().index(anchor_para._element) - 1,
                       "目录", f"插入 TOC 域（深度 {depth}，位置：{insert_label}）")
        else:
            _toc_paragraph(doc=doc, depth=depth)
            result.add("toc", len(doc.paragraphs) - 1, "目录", f"插入 TOC 域（深度 {depth}，位置：文档末尾）")


def _ensure_section_break_before_body(doc: Document, body_reg: Optional[Region],
                                       result: FormatResult) -> bool:
    """单节文档时，在正文区第一段前插入分节符（w:pPr/w:sectPr）。

    返回 True 表示已插入分节符，后续调用方应刷新 n_sections。
    """
    if len(doc.sections) > 1:
        return False
    if body_reg is None or body_reg.start >= len(doc.paragraphs):
        return False

    first_body_para = doc.paragraphs[body_reg.start]

    # 创建分节段落：<w:p><w:pPr><w:sectPr>...</w:sectPr></w:pPr></w:p>
    p_el = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    sectPr = OxmlElement("w:sectPr")

    # 复制页面布局（纸张大小、页边距）到封面节，保持封面页尺寸
    orig_sectPr = doc.sections[0]._sectPr
    for tag_name in ("w:pgSz", "w:pgMar"):
        child = orig_sectPr.find(qn(tag_name))
        if child is not None:
            sectPr.append(copy.deepcopy(child))

    # 分节类型：下一页
    type_el = OxmlElement("w:type")
    type_el.set(qn("w:val"), "nextPage")
    sectPr.append(type_el)

    pPr.append(sectPr)
    p_el.append(pPr)

    # 插入到正文区第一段之前
    first_body_para._element.addprevious(p_el)

    result.add("section", body_reg.start, "分节",
               "单节文档在正文前插入分节符，启用正文页码独立编号")
    return True


def format_document(doc: Document, rules: DocumentRules, regions: List[Region],
                    remove_placeholder: bool = False) -> FormatResult:
    """对 doc 应用 rules，返回修改记录。就地修改 doc。

    remove_placeholder：是否删除原目录占位段（默认保留，内容改动最小）。
    """
    result = FormatResult()
    paras = doc.paragraphs

    # ---- 1. 页面设置（仅第一节：避免覆盖多节文档差异化的页边距设计）----
    if doc.sections and rules.page is not None:
        _apply_page_rule(doc.sections[0], rules.page, result, 0)

    # ---- 2. 分区域处理段落 ----
    body_style = rules.body_text
    refs_style = body_style.merge(TextStyle(first_line_indent_chars=None))  # 参考文献不缩进

    # 区域 → 样式映射
    region_style = {}
    for reg in regions:
        if reg.kind == "references":
            region_style[(reg.start, reg.end)] = ("references", None)
        elif reg.kind == "cover":
            region_style[(reg.start, reg.end)] = ("cover", None)
        elif reg.kind == "summary":
            region_style[(reg.start, reg.end)] = ("summary", None)
        elif reg.kind == "toc":
            region_style[(reg.start, reg.end)] = ("toc", None)
        elif reg.kind == "acknowledgment":
            region_style[(reg.start, reg.end)] = ("acknowledgment", None)
        elif reg.kind == "body":
            region_style[(reg.start, reg.end)] = ("body", None)

    def region_of(idx: int):
        for (s, e), v in region_style.items():
            if s <= idx < e:
                return v
        return None

    # heading_level_of 需要 ParagraphInfo；先建立 段落索引 → 标题级别 映射
    lvl_map: dict = {}
    for pi in collect_paragraphs(doc):
        l = heading_level_of(pi, rules)
        if l is not None:
            lvl_map[pi.index] = l

    # 表格/图题索引 → caption 类型映射
    caption_map: dict = {}
    for pi in collect_paragraphs(doc):
        ctype = _detect_caption_type(pi.stripped)
        if ctype:
            caption_map[pi.index] = ctype

    # 公式段索引 → 编号映射
    formula_map: dict = {}
    for pi in collect_paragraphs(doc):
        fnum = _detect_formula_number(pi.stripped)
        if fnum:
            formula_map[pi.index] = fnum

    # 结构标题（摘要/目录/参考文献/致谢）→ 一律按一级标题样式居中
    structure_titles = (rules.summary_titles + rules.toc_titles +
                        rules.reference_titles + rules.acknowledgment_titles)

    def is_structure_title(text: str) -> bool:
        t = re.sub(r"\s+", "", text)
        return any(re.sub(r"\s+", "", x) == t for x in structure_titles)

    for idx, p in enumerate(paras):
        if not p.text.strip():
            continue
        region = region_of(idx)
        lvl = lvl_map.get(idx)
        if lvl is not None and region and region[0] in ("body", "acknowledgment", "references"):
            rule = rules.headings.get(lvl)
            if rule is None:
                continue
            _apply_heading(p, rule, idx, result)
        elif region and region[0] != "cover" and is_structure_title(p.text):
            # 结构标题样式（居中、黑体、一号标题字号）；封面区域不参与
            rule = rules.headings.get(1)
            if rule is not None:
                _apply_heading(p, rule, idx, result)
        elif region and region[0] == "body":
            ctype = caption_map.get(idx)
            if ctype == "table_caption":
                _apply_caption(p, rules.table_caption_style, idx, result, "表格")
            elif ctype == "figure_caption":
                _apply_caption(p, rules.figure_caption_style, idx, result, "图题")
            elif idx in formula_map:
                _apply_formula(p, rules.formula_style, formula_map[idx], idx, result, doc)
            else:
                _apply_body(p, body_style, idx, result, rules.body_first_line_indent)
        elif region and region[0] == "acknowledgment":
            _apply_body(p, body_style, idx, result, rules.body_first_line_indent)
        elif region and region[0] == "references":
            _apply_reference(p, refs_style, idx, result)

    # ---- 3. 分节（页眉/页码）：定位真实"正文节"再应用，不假定正文在最后一节 ----
    body_reg = next((r for r in regions if r.kind == "body"), None)
    # 单节文档：先在正文前插入分节符，让"正文页码从 1 重计"真正生效
    if _ensure_section_break_before_body(doc, body_reg, result):
        # 插入的分节段使正文区段落索引整体 +1，修正区域边界
        body_reg.start += 1
        body_reg.end += 1
    n_sections = len(doc.sections)
    body_sec_idx = -1
    if body_reg is not None and doc.paragraphs:
        # 优先用 body 区内第一个"标题级"段落的节定位正文节——
        # 比 body 第一段更准（第一段可能只是摘要/封面末尾的普通段）
        first_title_idx = next((i for i in range(body_reg.start, body_reg.end)
                                if i in lvl_map), None)
        if first_title_idx is not None:
            body_sec_idx = _paragraph_section_index(doc, first_title_idx)
        else:
            body_sec_idx = _paragraph_section_index(doc, body_reg.start)
    for sr in rules.sections:
        if sr.name != "正文" or n_sections == 0:
            continue
        if body_sec_idx >= 0 and body_sec_idx < n_sections:
            section = doc.sections[body_sec_idx]
            sec_label = f"节#{body_sec_idx}"
        else:
            section = doc.sections[-1]  # 回退：无法定位正文节
            body_sec_idx = n_sections - 1
            sec_label = "节#?（回退到末节）"
        if sr.header_text is not None:
            ok, note = _set_header_text(section, sr.header_text, sr.header_center)
            if ok:
                result.add("section", body_sec_idx, "页眉", f"设置页眉：{sr.header_text}")
            else:
                result.add("section", body_sec_idx, "页眉", note)
        if sr.footer_page_number:
            if n_sections == 1:
                # 单节文档无法实现"正文页码从 1 重计"（封面与正文同节）——
                # 跳过页码设置并警告，避免给封面也标上页码
                result.add("warning", 0, "页码",
                           "文档只有一个分节，无法实现“正文页码从 1 重计”（封面与正文同节）。"
                           "如需该效果，请在正文前插入分节符后重试")
            else:
                note = _set_footer_page(section, sr.page_number_format or "decimal",
                                        sr.page_number_start)
                start_txt = f"，起始 {sr.page_number_start}" if sr.page_number_start else ""
                result.add("section", body_sec_idx, "页码",
                           f"正文页码{start_txt}（{sec_label}）；{note}")

    # ---- 4. 目录 ----
    if rules.generate_toc and rules.toc_depth:
        _insert_toc(doc, rules.toc_depth, regions, result, remove_placeholder=remove_placeholder)

    return result


def _apply_heading(p, rule: HeadingRule, idx: int, result: FormatResult):
    before = p.text[:30]
    style = rule.text_style.merge(TextStyle(first_line_indent_chars=0.0))
    for run in p.runs:
        _set_run_font(run, style)
    _set_paragraph(p, style, clear_first_line=True)
    result.add("heading", idx, before, f"应用{rule.level}级标题样式")


def _apply_body(p, style: TextStyle, idx: int, result: FormatResult,
                indent_chars: float = 2.0):
    before = p.text[:30]
    effective = style.merge(TextStyle(first_line_indent_chars=indent_chars))
    for run in p.runs:
        _set_run_font(run, effective)
    _set_paragraph(p, effective)
    result.add("paragraph", idx, before, "应用正文样式")


def _apply_reference(p, style: TextStyle, idx: int, result: FormatResult):
    before = p.text[:30]
    for run in p.runs:
        _set_run_font(run, style)
    _set_paragraph(p, style)
    _set_first_line_indent(p, 0)  # 参考文献条目不缩进（显式清除，不依赖 merge 语义）
    result.add("paragraph", idx, before, "应用参考文献样式")


def _apply_caption(p, style: TextStyle, idx: int, result: FormatResult, label: str):
    """应用表格/图题样式：居中、无首行缩进，按规则设置字体与间距。"""
    before = p.text[:30]
    for run in p.runs:
        _set_run_font(run, style)
    _set_paragraph(p, style, clear_first_line=True)
    result.add("paragraph", idx, before, f"应用{label}样式")


def _apply_formula(p, style: TextStyle, num: str, idx: int, result: FormatResult, doc):
    """应用公式段落样式。

    - 段内已有制表符（Word 公式段常用 Tab 把编号推到行尾）→ 保留原对齐，
      设置右对齐制表位（文本宽度右缘），编号自动贴右端。
    - 无制表符 → 整段居中、清除首行缩进（编号仍紧随公式）。
    """
    from docx.enum.text import WD_TAB_ALIGNMENT
    before = p.text[:30]
    for run in p.runs:
        _set_run_font(run, style)
    has_tab = "\t" in p.text
    if has_tab:
        # 只清缩进与间距，不改对齐；设右对齐制表位
        _set_paragraph(p, style, clear_first_line=True)
        if doc.sections:
            s = doc.sections[0]
            text_w = s.page_width.mm - s.left_margin.mm - s.right_margin.mm
            pf = p.paragraph_format
            pf.tab_stops.clear_all()
            pf.tab_stops.add_tab_stop(Mm(max(text_w, 40.0)), WD_TAB_ALIGNMENT.RIGHT)
    else:
        centered = style.merge(TextStyle(alignment="center"))
        _set_paragraph(p, centered, clear_first_line=True)
    result.add("paragraph", idx, before, f"应用公式样式（编号 {num}）")


def _set_footer_page(section, fmt: str, start: Optional[int]) -> str:
    """设置页脚页码（安全模式），返回操作说明。

    页脚已有非空内容时不覆盖，页码追加到新段落。
    """
    section.footer.is_linked_to_previous = False
    existing = "".join(p.text for p in section.footer.paragraphs).strip()
    fp = section.footer.paragraphs[0]
    if existing:
        new_p = section.footer.add_paragraph()
        new_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_page_number_field(new_p, fmt)
        note = f"页脚已有内容『{existing[:30]}』，页码已追加到新段落（原文保留）"
    else:
        fp.text = ""
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_page_number_field(fp, fmt)
        note = "页脚插入页码"
    _set_page_number_format(section, fmt)
    if start is not None:
        _set_page_number_start(section, start)
    return note
