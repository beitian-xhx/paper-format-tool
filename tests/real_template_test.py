"""真实模板端到端测试 —— 用从高校官网下载的真实论文模板验证工具。

运行：python tests/real_template_test.py
数据：samples/real_templates/*.docx（东南大学 / 南航×2 / 上海交大 / 常州大学×2）

对每个模板：
  1. extract_rules 提取格式规则（不应崩溃，规则应合理）
  2. 用提取的规则对样例草稿排版（端到端）
  3. 内容不变性校验：正文/表格零改动（硬差异为空）
  4. 打印提取的正文/标题样式，人工核对字体是否正确（eastAsia 槽）
"""
from __future__ import annotations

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

from src.formatter import format_document  # noqa: E402
from src.rules import default_rules  # noqa: E402
from src.structure import detect_regions  # noqa: E402
from src.template_parser import extract_rules  # noqa: E402
from src.verify import compare, snapshot  # noqa: E402

TMPL_DIR = Path(__file__).resolve().parent.parent / "samples" / "real_templates"
TMP = Path(__file__).resolve().parent / "tmp"
TMP.mkdir(exist_ok=True)
DRAFT = Path(__file__).resolve().parent.parent / "samples" / "draft_sample.docx"

PASS: list[str] = []
FAIL: list[str] = []


def check(name: str, cond: bool, detail: str = ""):
    if cond:
        PASS.append(name)
        print(f"  ✅ {name}")
    else:
        FAIL.append(name)
        print(f"  ❌ {name}  {detail}")


def main() -> int:
    tmpls = sorted(TMPL_DIR.glob("*.docx"))
    if not tmpls:
        print("没有真实模板文件，请先下载到 samples/real_templates/")
        return 1

    draft_doc = Document(DRAFT)
    draft_before = snapshot(draft_doc)

    for tf in tmpls:
        name = tf.stem
        print(f"\n### 模板：{name}")
        try:
            rules = extract_rules(str(tf), target_rules=default_rules())
        except Exception as e:  # noqa: BLE001
            check(f"{name}: extract_rules 不崩溃", False, str(e))
            continue
        check(f"{name}: extract_rules 成功", True)

        # 打印提取的规则（人工核对字体槽）
        bt = rules.body_text
        print(f"    正文: 中文字体={bt.font_name} 西文字体={bt.font_name_ascii} "
              f"字号={bt.font_size_pt} 行距={bt.line_spacing}")
        for lvl in sorted(rules.headings):
            h = rules.headings[lvl]
            print(f"    标题{lvl}: 字体={h.text_style.font_name} 西文={h.text_style.font_name_ascii} "
                  f"字号={h.text_style.font_size_pt} 加粗={h.text_style.bold}")

        # 端到端：对样例草稿排版
        try:
            doc = Document(DRAFT)
            regions, _ = detect_regions(doc, rules)
            res = format_document(doc, rules, regions)
            hard, soft = compare(draft_before, snapshot(doc))
        except Exception as e:  # noqa: BLE001
            check(f"{name}: 端到端排版不崩溃", False, str(e))
            continue
        check(f"{name}: 端到端排版成功（{len(res.changes)} 处修改）", True)
        check(f"{name}: 内容零改动（硬差异为空）", not hard, str(hard)[:200])
        if soft:
            print(f"    [软提示] {'; '.join(soft)}")

    print()
    print(f"真实模板测试：{len(PASS)} 通过 / {len(FAIL)} 失败")
    if FAIL:
        print("失败项：", "；".join(FAIL))
        return 1
    print("全部通过 ✅")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
