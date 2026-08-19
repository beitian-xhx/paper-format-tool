"""格式规则数据模型 —— 论文排版的"目标格式"描述。

所有规则均为可空 dataclass：None 表示"不修改该项"，
使规则可以来自模板提取、配置文件或内置默认，且可局部覆盖。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional


@dataclass
class TextStyle:
    """文本+段落样式规则（作用于 run 与 paragraph）"""
    font_name: Optional[str] = None          # 中文字体（宋体/黑体/楷体...）
    font_name_ascii: Optional[str] = None    # 西文字体（Times New Roman...）
    font_size_pt: Optional[float] = None     # 字号（磅，小四=12, 五号=10.5）
    bold: Optional[bool] = None
    italic: Optional[bool] = None
    # 段落属性
    line_spacing: Optional[float] = None        # 多倍行距（1.5）
    line_spacing_pt: Optional[float] = None     # 固定值行距（磅），优先于 line_spacing
    space_before_pt: Optional[float] = None
    space_after_pt: Optional[float] = None
    first_line_indent_chars: Optional[float] = None  # 首行缩进（字符数，如 2）
    left_indent_pt: Optional[float] = None
    right_indent_pt: Optional[float] = None
    alignment: Optional[str] = None           # left / center / right / justify
    outline_level: Optional[int] = None       # 大纲级别 0-8（影响导航与目录）

    def merge(self, other: "TextStyle") -> "TextStyle":
        """other 的非空字段覆盖 self，返回新对象"""
        merged = TextStyle()
        for f in self.__dataclass_fields__:
            v = getattr(other, f)
            setattr(merged, f, v if v is not None else getattr(self, f))
        return merged


@dataclass
class PageRule:
    """页面设置"""
    page_width_mm: Optional[float] = None
    page_height_mm: Optional[float] = None
    margin_top_mm: Optional[float] = None
    margin_bottom_mm: Optional[float] = None
    margin_left_mm: Optional[float] = None
    margin_right_mm: Optional[float] = None
    header_distance_mm: Optional[float] = None
    footer_distance_mm: Optional[float] = None


@dataclass
class SectionRule:
    """分节规则：封面/摘要/正文/参考文献 等节各自的页眉页码"""
    name: str
    header_text: Optional[str] = None                 # 页眉文本（None=不修改）
    header_center: bool = True
    footer_page_number: Optional[bool] = False        # 是否显示页码
    page_number_format: Optional[str] = None          # decimal / lowerRoman / upperRoman
    page_number_start: Optional[int] = None           # 页码起始值（正文通常从 1 重新计）
    title_page: Optional[bool] = None                 # 首页不同


@dataclass
class HeadingRule:
    """标题层级规则"""
    level: int                                        # 1-6
    match_patterns: List[str] = field(default_factory=list)  # 正则前缀，如 ["^第[一二三四五六七八九十]+章", "^\\d+\\.\\s?"]
    text_style: TextStyle = field(default_factory=TextStyle)


@dataclass
class DocumentRules:
    """整篇文档的规则集合"""
    page: Optional[PageRule] = None
    body_text: TextStyle = field(default_factory=TextStyle)          # 正文样式
    body_first_line_indent: Optional[float] = 2.0                    # 正文默认首行缩进 2 字符
    headings: Dict[int, HeadingRule] = field(default_factory=dict)
    sections: List[SectionRule] = field(default_factory=list)
    generate_toc: bool = True
    toc_depth: int = 3
    # 结构识别关键词
    summary_titles: List[str] = field(default_factory=lambda: ["摘要", "Abstract", "ABSTRACT"])
    toc_titles: List[str] = field(default_factory=lambda: ["目录", "目  录"])
    reference_titles: List[str] = field(default_factory=lambda: ["参考文献"])
    acknowledgment_titles: List[str] = field(default_factory=lambda: ["致谢", "谢辞"])
    # 表格/图题样式
    table_caption_style: TextStyle = field(default_factory=lambda: TextStyle(
        font_name="黑体", font_name_ascii="Times New Roman",
        font_size_pt=10.5, bold=True, alignment="center",
        space_before_pt=6.0, space_after_pt=3.0,
    ))
    figure_caption_style: TextStyle = field(default_factory=lambda: TextStyle(
        font_name="宋体", font_name_ascii="Times New Roman",
        font_size_pt=10.5, bold=False, alignment="center",
        space_before_pt=3.0, space_after_pt=6.0,
    ))
    # 公式段落样式（居中与否由排版引擎按段落内是否已有制表符动态决定）
    formula_style: TextStyle = field(default_factory=lambda: TextStyle(
        font_name="宋体", font_name_ascii="Times New Roman",
        font_size_pt=12.0,
    ))


def default_rules() -> DocumentRules:
    """内置默认规则：通用高校毕业论文格式（可被模板提取覆盖）"""
    return DocumentRules(
        page=PageRule(
            page_width_mm=210.0, page_height_mm=297.0,  # A4
            margin_top_mm=25.0, margin_bottom_mm=25.0,
            margin_left_mm=30.0, margin_right_mm=25.0,
        ),
        body_text=TextStyle(
            font_name="宋体", font_name_ascii="Times New Roman",
            font_size_pt=12.0,  # 小四
            line_spacing=1.5,
            alignment="justify",
        ),
        headings={
            1: HeadingRule(
                level=1,
                match_patterns=[
                    r"^第[一二三四五六七八九十百]+章",   # 第一章
                    r"^第\d+章",                        # 第1章
                    r"^第[一二三四五六七八九十百]+部分",  # 第一部分
                    r"^[一二三四五六七八九十]+、",        # 一、
                    r"^[1-9]\s",                        # 3 系统设计
                    r"^[1-9]\s+",                       # 3  系统设计（多空格）
                ],
                text_style=TextStyle(font_name="黑体", font_name_ascii="Times New Roman",
                                     font_size_pt=16.0, bold=True,
                                     space_before_pt=12.0, space_after_pt=12.0,
                                     alignment="center", outline_level=0),
            ),
            2: HeadingRule(
                level=2,
                match_patterns=[
                    r"^\d+\.\d+(?!\.\d)",   # 1.1（排除 1.1.1）
                    r"^[（(][一二三四五六七八九十]+[）)]",  # （一）
                ],
                text_style=TextStyle(font_name="黑体", font_name_ascii="Times New Roman",
                                     font_size_pt=14.0, bold=True,
                                     space_before_pt=6.0, space_after_pt=6.0,
                                     alignment="left", outline_level=1),
            ),
            3: HeadingRule(
                level=3,
                match_patterns=[r"^\d+\.\d+\.\d+"],
                text_style=TextStyle(font_name="黑体", font_name_ascii="Times New Roman",
                                     font_size_pt=12.0, bold=True,
                                     space_before_pt=3.0, space_after_pt=3.0,
                                     alignment="left", outline_level=2),
            ),
        },
        sections=[
            SectionRule(name="正文", footer_page_number=True,
                        page_number_format="decimal", page_number_start=1),
        ],
    )
