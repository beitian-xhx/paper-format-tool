"""边界场景回归测试 —— 运行：python tests/run_checks.py

覆盖：内容不变性、footer/页眉保护、表格文本、损坏/老格式/加密文件、
覆盖原稿保护、无目录文档、占位段开关、多节页码、标题误伤启发式。
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

# 中文 Windows 控制台默认 GBK，✅/❌ 等字符直接 print 会崩（UnicodeEncodeError）
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001 —— 部分环境无 reconfigure
    pass

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from docx import Document  # noqa: E402
from docx.enum.section import WD_SECTION  # noqa: E402

from src.main import check_docx_file, main  # noqa: E402
from src.verify import compare, snapshot  # noqa: E402

TMP = Path(__file__).resolve().parent / "tmp"
TMP.mkdir(exist_ok=True)

PASS: list[str] = []
FAIL: list[str] = []


def check(name: str, cond: bool, detail: str = ""):
    if cond:
        PASS.append(name)
        print(f"  ✅ {name}")
    else:
        FAIL.append(name)
        print(f"  ❌ {name}  {detail}")


def make_multi_section_doc(path: Path, footer_text: str = "机密文件"):
    """构造两节文档：封面节 + 正文节（正文节页脚带已有内容）"""
    doc = Document()
    doc.add_paragraph("封面内容")
    doc.add_paragraph("论文题目")
    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_paragraph("第一章 绪论")
    doc.add_paragraph("这是正文第一段，用于测试。")
    doc.add_paragraph("1.1 研究背景")
    doc.add_paragraph("研究背景正文内容。")
    doc.sections[-1].footer.paragraphs[0].text = footer_text
    doc.save(path)
    return path


def make_table_doc(path: Path):
    doc = Document()
    doc.add_paragraph("第一章 绪论")
    doc.add_paragraph("表格如下：")
    t = doc.add_table(rows=2, cols=2)
    t.rows[0].cells[0].text = "字段A"
    t.rows[0].cells[1].text = "字段B"
    t.rows[1].cells[0].text = "值1"
    t.rows[1].cells[1].text = "值2"
    doc.add_paragraph("表格后的正文段落。")
    doc.save(path)
    return path


def make_no_toc_doc(path: Path):
    doc = Document()
    doc.add_paragraph("第一章 绪论")
    doc.add_paragraph("没有目录标题的文档正文。")
    doc.save(path)
    return path


def make_long_numbered_para_doc(path: Path):
    """编号开头但超长文本的正文段——不应被误判为标题"""
    doc = Document()
    doc.add_paragraph("第一章 绪论")
    doc.add_paragraph(
        "2024.06 本段以数字编号开头但实际是正文长段落，"
        "内容长度超过标题启发式上限六十个字符，应当保持正文样式而不被当作标题处理，"
        "这段文字会很长以便触发标题长度保护逻辑的判定条件并验证其正确性。"
    )
    doc.save(path)
    return path


def footer_texts(path: Path) -> list[str]:
    doc = Document(path)
    out = []
    for sec in doc.sections:
        try:
            out.append("".join(p.text for p in sec.footer.paragraphs))
        except Exception:  # noqa: BLE001
            out.append("")
    return out


print("== 场景1：多节文档 + 已有页脚 → 页脚原文保留、页码追加 ==")
p1 = make_multi_section_doc(TMP / "s1.docx")
before1 = snapshot(Document(p1))
rc = main([str(p1), "-o", str(TMP / "s1_out.docx"), "--no-toc", "-r", str(TMP / "s1_report.md")])
check("main 退出码 0", rc == 0, f"rc={rc}")
d1 = Document(TMP / "s1_out.docx")
check("内容零改动", compare(before1, snapshot(d1))[0] == [], str(compare(before1, snapshot(d1))))
fts = "".join(footer_texts(TMP / "s1_out.docx"))
check("页脚原文保留", "机密文件" in fts, fts)
ft_xml = "".join(sec.footer._element.xml for sec in d1.sections)
check("页脚含 PAGE 域", "PAGE" in ft_xml)
pg = "".join(str(s._sectPr.xml) for s in d1.sections)
check("最后一节页码从 1 重计", 'w:start="1"' in pg, pg[-200:])

print("== 场景2：表格文档 → 表格文本零改动 ==")
p2 = make_table_doc(TMP / "s2.docx")
before2 = snapshot(Document(p2))
rc = main([str(p2), "-o", str(TMP / "s2_out.docx"), "--no-toc"])
check("main 退出码 0", rc == 0, f"rc={rc}")
d2 = Document(TMP / "s2_out.docx")
check("表格文本不变", compare(before2, snapshot(d2))[0] == [], str(compare(before2, snapshot(d2))))

print("== 场景3：损坏文件 / 老格式 / 加密 ==")
bad = TMP / "bad.docx"
bad.write_bytes(b"\x00\x01\x02not a zip at all")
check("非 docx 被拦截", check_docx_file(bad) is not None)
olddoc = TMP / "old.doc"
olddoc.write_bytes(b"\xd0\xcf\x11\xe0 old doc magic")
check(".doc 老格式被拦截", "docx" in (check_docx_file(olddoc) or ""))
enc = TMP / "enc.docx"
with zipfile.ZipFile(enc, "w") as zf:
    zf.writestr("EncryptedPackage", b"fake")
check("加密文档被拦截", "加密" in (check_docx_file(enc) or ""))

print("== 场景3.5：txt / md 草稿适配 ==")
txtf = TMP / "s35.txt"
txtf.write_text("第一章 绪论\n1.1 背景\n这是 txt 草稿正文。\n", encoding="utf-8")
check("txt 草稿通过体检", check_docx_file(txtf) is None)
rc = main([str(txtf), "-o", str(TMP / "s35_out.docx"), "--no-toc"])
check("txt 草稿排版成功（退出码 0）", rc == 0, f"rc={rc}")
d35 = Document(TMP / "s35_out.docx")
check("txt 排版输出为 docx 且内容保留", any("背景" in p.text for p in d35.paragraphs))
mdf = TMP / "s35.md"
mdf.write_text("# 第一章 绪论\n## 1.1 背景\n正文。\n", encoding="utf-8")
rc = main([str(mdf), "-o", str(TMP / "s35b_out.docx"), "--no-toc"])
check("md 草稿排版成功（退出码 0）", rc == 0, f"rc={rc}")
html_fake = TMP / "s35_fake.docx"
html_fake.write_text("<!DOCTYPE html><html><body>假的</body></html>", encoding="utf-8")
check("HTML 假 docx 提取正文成功", check_docx_file(html_fake) is None)
rc = main([str(html_fake), "-o", str(TMP / "s35c_out.docx"), "--no-toc"])
check("HTML 假 docx 排版成功（退出码 0）", rc == 0, f"rc={rc}")
html_empty = TMP / "s35_empty.docx"
html_empty.write_text("<html><head><title>首页</title></head><body></body></html>", encoding="utf-8")
rc = main([str(html_empty), "-o", str(TMP / "s35d_out.docx"), "--no-toc"])
check("空 HTML（无正文）排版被拒（退出码非 0）", rc != 0, f"rc={rc}")

print("== 场景4：输出路径 = 原稿 → 拒绝覆盖 ==")
p4 = TMP / "s4.docx"
make_no_toc_doc(p4)
rc = main([str(p4), "-o", str(p4)])
check("拒绝覆盖原稿（退出码 1）", rc == 1, f"rc={rc}")

print("== 场景5：无目录标题 → TOC 追加末尾，内容校验通过 ==")
p5 = make_no_toc_doc(TMP / "s5.docx")
before5 = snapshot(Document(p5))
rc = main([str(p5), "-o", str(TMP / "s5_out.docx")])
check("main 退出码 0", rc == 0, f"rc={rc}")
d5 = Document(TMP / "s5_out.docx")
check("内容零改动（TOC 段为已知例外）", compare(before5, snapshot(d5))[0] == [],
      str(compare(before5, snapshot(d5))))

print("== 场景6：--replace-toc-placeholder → 占位删除且校验报警 ==")
p6 = TMP / "s6.docx"
doc6 = Document()
doc6.add_paragraph("目  录")
doc6.add_paragraph("（此处应有目录，将由工具自动生成）")
doc6.add_paragraph("第一章 绪论")
doc6.add_paragraph("正文内容。")
doc6.save(p6)
before6 = snapshot(Document(p6))
rc = main([str(p6), "-o", str(TMP / "s6_out.docx"), "--replace-toc-placeholder", "--strict"])
check("strict 下占位删除 → 退出码 2", rc == 2, f"rc={rc}")

print("== 场景7：标题误伤启发式（超长编号正文段不被当标题） ==")
p7 = make_long_numbered_para_doc(TMP / "s7.docx")
before7 = snapshot(Document(p7))
rc = main([str(p7), "-o", str(TMP / "s7_out.docx"), "--no-toc"])
check("main 退出码 0", rc == 0, f"rc={rc}")
d7 = Document(TMP / "s7_out.docx")
long_para = [p for p in d7.paragraphs if p.text.startswith("2024.06")]
# 正文样式应写入字符单位缩进 firstLineChars="200"；若被误判为标题则无缩进
xml7 = long_para[0]._element.xml if long_para else ""
check("长文本段保持正文样式（未变标题）",
      len(long_para) == 1 and 'w:firstLineChars="200"' in xml7,
      "被误判为标题" if not long_para else xml7[:200])

print("== 场景8：单节文档页码 → 自动插入分节符，正文页码从 1 重计 ==")
p8 = TMP / "s8.docx"
make_no_toc_doc(p8)
rc = main([str(p8), "-o", str(TMP / "s8_out.docx"), "--no-toc", "-r", str(TMP / "s8_report.md")])
check("main 退出码 0", rc == 0, f"rc={rc}")
r8 = (TMP / "s8_report.md").read_text(encoding="utf-8")
check("报告含分节提示", "插入分节符" in r8)
d8 = Document(TMP / "s8_out.docx")
check("文档现在有两个分节", len(d8.sections) == 2, f"sections={len(d8.sections)}")
check("正文节（#1）写页码起始", 'w:start="1"' in d8.sections[1]._sectPr.xml,
      d8.sections[1]._sectPr.xml[:200])

print("== 场景9：有摘要、无目录 → 正文不被吞进 summary 区（H1 回归） ==")
p9 = TMP / "s9.docx"
doc9 = Document()
doc9.add_paragraph("论文题目")
doc9.add_paragraph("摘  要")
doc9.add_paragraph("这是摘要内容。")
doc9.add_paragraph("第一章 绪论")
doc9.add_paragraph("这是正文段落，应被正常排版。")
doc9.save(p9)
from src.structure import detect_regions, heading_level_of  # noqa: E402
from src.rules import default_rules  # noqa: E402
d9 = Document(p9)
regs9, paras9 = detect_regions(d9, default_rules())
kinds9 = [r.kind for r in regs9]
check("存在 body 区", "body" in kinds9, str(kinds9))
body_start9 = next((r.start for r in regs9 if r.kind == "body"), -1)
check("body 区从“第一章”开始（未被 summary 吞掉）", body_start9 == 3, f"body_start={body_start9}")
check("“第一章 绪论”识别为一级标题", heading_level_of(paras9[3], default_rules()) == 1,
      str(heading_level_of(paras9[3], default_rules())))

print("== 场景10：无结构标记 + 开头居中封面 → 封面保持原格式（H3 回归） ==")
p10 = TMP / "s10.docx"
doc10 = Document()
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
for t in ("毕业论文", "题目：某某系统", "学院：计算机学院"):
    p = doc10.add_paragraph(t)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
doc10.add_paragraph("第一章 绪论")
doc10.add_paragraph("正文段落内容。")
doc10.save(p10)
d10 = Document(p10)
regs10, _ = detect_regions(d10, default_rules())
kinds10 = [r.kind for r in regs10]
check("识别出 cover 区", "cover" in kinds10, str(kinds10))
cover_start10 = next((r.start for r in regs10 if r.kind == "cover"), -1)
check("cover 区包含开头封面段", cover_start10 == 0, f"cover_start={cover_start10}")

print("== 场景11：第1章 / 3 系统设计 / 一、 / （一） 式章节识别（M7 回归） ==")
p11 = TMP / "s11.docx"
doc11 = Document()
for t in ("第1章 绪论", "3 系统设计", "一、需求分析", "（一）功能需求", "1.1 研究背景", "1.1.1 细节"):
    doc11.add_paragraph(t)
doc11.save(p11)
d11 = Document(p11)
_, paras11 = detect_regions(d11, default_rules())
levels11 = [heading_level_of(p, default_rules()) for p in paras11]
check("第1章 → 一级", levels11[0] == 1, str(levels11))
check("3 系统设计 → 一级", levels11[1] == 1, str(levels11))
check("一、 → 一级", levels11[2] == 1, str(levels11))
check("（一） → 二级", levels11[3] == 2, str(levels11))
check("1.1 → 二级", levels11[4] == 2, str(levels11))
check("1.1.1 → 三级", levels11[5] == 3, str(levels11))

print("== 场景12：三节文档，正文在第二节 → 页码写在正文节（M8 回归） ==")
p12 = TMP / "s12.docx"
doc12 = Document()
doc12.add_paragraph("封面标题")
doc12.add_section(WD_SECTION.NEW_PAGE)
doc12.add_paragraph("第一章 绪论")
doc12.add_paragraph("正文内容。")
doc12.add_section(WD_SECTION.NEW_PAGE)
doc12.add_paragraph("附录A 数据")
doc12.save(p12)
rc = main([str(p12), "-o", str(TMP / "s12_out.docx"), "--no-toc"])
check("main 退出码 0", rc == 0, f"rc={rc}")
d12 = Document(TMP / "s12_out.docx")
# 正文节（第二节）应写 w:start，附录节（第三节）不应写
sects = d12.sections
check("文档三节", len(sects) == 3, str(len(sects)))
check("正文节（#1）写页码起始", 'w:start="1"' in sects[1]._sectPr.xml, sects[1]._sectPr.xml[:200])
check("附录节（#2）不写页码起始", 'w:start' not in sects[2]._sectPr.xml, sects[2]._sectPr.xml[:200])

print("== 场景13：表格/图题 caption + 公式编号格式化 ==")
p13 = TMP / "s13.docx"
doc13 = Document()
doc13.add_paragraph("第一章 绪论")
doc13.add_paragraph("表1-1 系统功能对照表")
doc13.add_paragraph("图1-1 系统总体架构")
doc13.add_paragraph("E = mc²    (1-1)")
doc13.add_paragraph("F = G·m₁m₂/r²　　（1-2）")
doc13.add_paragraph("正文引用说明（见图3-1）不应被当公式。")
doc13.add_paragraph("这是普通正文段落。")
doc13.save(p13)
before13 = snapshot(Document(p13))
rc = main([str(p13), "-o", str(TMP / "s13_out.docx"), "--no-toc", "-r", str(TMP / "s13_report.md")])
check("main 退出码 0", rc == 0, f"rc={rc}")
check("内容零改动", compare(before13, snapshot(Document(TMP / "s13_out.docx")))[0] == [],
      str(compare(before13, snapshot(Document(TMP / "s13_out.docx")))[0])[:200])
d13 = Document(TMP / "s13_out.docx")
xml13 = "\n".join(p._element.xml for p in d13.paragraphs)
r13 = (TMP / "s13_report.md").read_text(encoding="utf-8")
check("报告含表格 caption 处理", "应用表格样式" in r13, r13[:400])
check("报告含图题处理", "应用图题样式" in r13, r13[:400])
check("报告含公式编号处理", "应用公式样式（编号 1-1）" in r13, r13[:400])
check("报告含公式编号2处理", "应用公式样式（编号 1-2）" in r13, r13[:400])
check("公式段已居中", 'w:jc w:val="center"' in xml13, xml13[:300])
from src.structure import _detect_formula_number  # noqa: E402
check("公式编号识别 1-1", _detect_formula_number("E = mc²    (1-1)") == "1-1",
      str(_detect_formula_number("E = mc²    (1-1)")))
check("公式编号识别 1-2", _detect_formula_number("F = G·m₁m₂/r²　　（1-2）") == "1-2",
      str(_detect_formula_number("F = G·m₁m₂/r²　　（1-2）")))
check("图引用不误判为公式", _detect_formula_number("正文引用说明（见图3-1）不应被当公式。") is None,
      str(_detect_formula_number("正文引用说明（见图3-1）不应被当公式。")))
quote_line = next((ln for ln in r13.splitlines() if "正文引用" in ln), "")
check("图引用段按正文排版", "应用正文样式" in quote_line, quote_line)

print()
print(f"结果：{len(PASS)} 通过 / {len(FAIL)} 失败")
if FAIL:
    print("失败项：", "；".join(FAIL))
    sys.exit(1)
print("全部通过 ✅")
