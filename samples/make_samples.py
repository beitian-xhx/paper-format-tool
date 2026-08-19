"""生成测试样本：一份"乱格式草稿"和一份"学校格式模板"。运行：python make_samples.py"""
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt

HERE = Path(__file__).parent


def make_template():
    """模拟学校下发的空白模板：页面设置 + 标题/正文样式"""
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.top_margin = s.bottom_margin = Mm(25)
    s.left_margin, s.right_margin = Mm(30), Mm(25)
    s.header_distance, s.footer_distance = Mm(15), Mm(17.5)

    def add(text, size, bold, font, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=0):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = font
        from docx.oxml.ns import qn
        run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
        p.alignment = align
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        return p

    add("第一章 绪论", 16, True, "黑体", WD_ALIGN_PARAGRAPH.CENTER, 12, 12)
    add("1.1 研究背景", 14, True, "黑体", WD_ALIGN_PARAGRAPH.LEFT, 6, 6)
    add("1.1.1 研究意义", 12, True, "黑体", WD_ALIGN_PARAGRAPH.LEFT, 3, 3)
    add("这是模板正文样例。宋体小四、1.5 倍行距、首行缩进两字符。", 12, False, "宋体")
    p = add("参考文献", 16, True, "黑体", WD_ALIGN_PARAGRAPH.CENTER, 12, 12)
    add("[1] 张三. 示例文献[M]. 北京: 某出版社, 2020.", 12, False, "宋体")
    doc.save(HERE / "template_sample.docx")
    print("已生成 template_sample.docx")


def make_draft():
    """模拟学生混乱的草稿：字体字号乱、行距乱、无标题大纲、页码乱"""
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.top_margin = s.bottom_margin = Mm(25.4)
    s.left_margin, s.right_margin = Mm(31.7), Mm(31.7)

    def add(text, size, font="宋体", align=None, bold=False, spacing=None, indent=None):
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.name = font
        from docx.oxml.ns import qn
        r._element.rPr.rFonts.set(qn("w:eastAsia"), font)
        if align is not None:
            p.alignment = align
        if spacing is not None:
            p.paragraph_format.line_spacing = spacing
        if indent is not None:
            p.paragraph_format.first_line_indent = Pt(indent)
        return p

    # 封面（乱）
    add("毕业论文", 26, "宋体", WD_ALIGN_PARAGRAPH.CENTER, True)
    add("题目：某某系统设计与实现", 16, "宋体", WD_ALIGN_PARAGRAPH.CENTER)
    add("学院：计算机学院", 12, "宋体", WD_ALIGN_PARAGRAPH.CENTER)
    # 摘要
    add("摘 要", 16, "黑体", WD_ALIGN_PARAGRAPH.CENTER, True)
    add("本文设计并实现了一个系统，解决了若干问题。这是摘要内容，字体应该被归一化。", 12, "楷体")
    # 目录占位
    add("目  录", 16, "黑体", WD_ALIGN_PARAGRAPH.CENTER, True)
    add("（此处应有目录，将由工具自动生成）", 10.5, "宋体")
    # 正文：标题全手动加粗、无大纲级别
    add("第一章 绪论", 15, "宋体", WD_ALIGN_PARAGRAPH.CENTER, True)
    add("1.1 研究背景", 14, "黑体")
    add("随着信息技术的发展，某某领域迎来了新的机遇。这一段正文字号偏大，行距偏紧。", 14, "宋体", spacing=1.0)
    add("1.1.1 研究意义", 12, "黑体")
    add("本研究具有重要的理论意义和实践价值。这是正文第二段。", 10.5, "仿宋", spacing=2.0)
    # 表格题注 + 表格
    add("表1-1 系统功能对照表", 12, "宋体", WD_ALIGN_PARAGRAPH.CENTER)
    t = doc.add_table(rows=2, cols=2)
    t.rows[0].cells[0].text = "功能"
    t.rows[0].cells[1].text = "说明"
    t.rows[1].cells[0].text = "登录"
    t.rows[1].cells[1].text = "用户身份校验"
    # 图题
    add("图1-1 系统总体架构", 12, "宋体", WD_ALIGN_PARAGRAPH.CENTER)
    # 公式段（含编号）
    add("E = mc²    (1-1)", 12, "宋体")
    add("F = G·m₁m₂/r²　　（1-2）", 12, "宋体")
    add("第二章 相关技术", 15, "宋体", WD_ALIGN_PARAGRAPH.CENTER, True)
    add("2.1 技术栈概述", 14, "黑体")
    add("本章介绍项目使用的关键技术，包括前端、后端与数据库。", 12, "宋体", spacing=1.5)
    # 参考文献
    add("参考文献", 16, "黑体", WD_ALIGN_PARAGRAPH.CENTER, True)
    add("[1] 张三. 示例文献[M]. 北京: 某出版社, 2020.", 12, "宋体")
    add("[2] 李四. 某某技术综述[J]. 计算机学报, 2021.", 12, "宋体")
    # 致谢
    add("致 谢", 16, "黑体", WD_ALIGN_PARAGRAPH.CENTER, True)
    add("感谢导师的悉心指导。", 12, "宋体")
    doc.save(HERE / "draft_sample.docx")
    print("已生成 draft_sample.docx")


if __name__ == "__main__":
    make_template()
    make_draft()
