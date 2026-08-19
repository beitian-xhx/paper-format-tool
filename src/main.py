"""论文格式一键排版助手 —— CLI 入口。

用法示例：
    python -m src.main 草稿.docx --template 学校模板.docx -o 排版后.docx
    python -m src.main 草稿.docx --report 修改报告.md --strict

规则优先级：--template 提取的规则 > 内置默认规则。
每次排版前后自动做内容不变性校验：正文与表格文本零改动才会放心输出。
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from docx import Document

from .fileio import KIND_MESSAGES, load_draft_bytes, sniff_document_type
from .formatter import format_document
from .rules import default_rules
from .structure import detect_regions
from .template_parser import extract_rules
from .verify import compare, snapshot


def check_docx_file(path: Path) -> str:
    """对输入文件做基本体检，返回错误信息；None 表示通过。

    放行 docx / txt / md / html / rtf（html/rtf 由加载层做正文提取），
    其余类型（加密 docx、老式 .doc、PDF 等）按魔数精确识别并针对性提示。
    """
    try:
        data = path.read_bytes()
    except OSError as e:
        return f"[错误] 无法打开文件：{e}"
    kind = sniff_document_type(data)
    if kind in ("docx", "txt", "html", "rtf"):
        return None
    msg = KIND_MESSAGES.get(kind, KIND_MESSAGES["unknown"])
    return f"[错误] {path}：{msg}"


def _load_draft_doc(path: Path) -> Document:
    """读取草稿 → Document。txt/md/html/rtf 先转 docx；docx 直接解析。"""
    data = path.read_bytes()
    return load_draft_bytes(data)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="paper-format",
        description="毕业论文格式一键排版助手（只改格式，不改内容）",
    )
    # 修正控制台编码：exe 打包后不继承 PYTHONIOENCODING，GBK 控制台打印中文/特殊符号会崩
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    parser.add_argument("draft", help="草稿路径（.docx / .txt / .md，老式 .doc 请先另存为 .docx）")
    parser.add_argument("-t", "--template", help="学校格式模板 docx（从中提取格式规则）")
    parser.add_argument("-o", "--out", help="输出 docx 路径（默认 草稿_已排版.docx）")
    parser.add_argument("-r", "--report", help="修改报告输出路径（默认不输出）")
    parser.add_argument("--no-toc", action="store_true", help="不生成目录")
    parser.add_argument("--replace-toc-placeholder", action="store_true",
                        help="删除原目录区的占位段落（默认保留原文，仅插入目录域）")
    parser.add_argument("--strict", action="store_true",
                        help="内容校验不通过时中止输出（退出码 2）——默认已是严格模式，此参数为兼容保留")
    parser.add_argument("--force", action="store_true",
                        help="内容校验不通过时仍强制输出（高风险，仅当你确认差异是预期的，如主动删除占位目录）")
    args = parser.parse_args(argv)

    draft_path = Path(args.draft)
    if not draft_path.exists():
        print(f"[错误] 找不到草稿文件：{draft_path}", file=sys.stderr)
        return 1

    err = check_docx_file(draft_path)
    if err:
        print(err, file=sys.stderr)
        return 1

    rules = default_rules()
    if args.template:
        tpl = Path(args.template)
        if not tpl.exists():
            print(f"[错误] 找不到模板文件：{tpl}", file=sys.stderr)
            return 1
        terr = check_docx_file(tpl)
        if terr:
            print(terr, file=sys.stderr)
            return 1
        print(f"[1/5] 从模板提取规则：{tpl}")
        try:
            rules = extract_rules(str(tpl), target_rules=rules)
        except Exception as e:  # noqa: BLE001 —— 模板解析失败不应裸崩溃
            print(f"[错误] 模板解析失败：{e}", file=sys.stderr)
            return 1
    else:
        print("[1/5] 使用内置默认规则（未提供 --template）")

    print(f"[2/5] 读取草稿：{draft_path}")
    try:
        doc = _load_draft_doc(draft_path)
    except ValueError as e:
        print(f"[错误] {e}", file=sys.stderr)
        return 1
    except Exception as e:  # noqa: BLE001
        print(f"[错误] 无法读取文档：{e}", file=sys.stderr)
        print("       若文件由 WPS/LibreOffice 生成，请先另存为 Word 兼容格式再试。",
              file=sys.stderr)
        return 1

    # 排版前快照（内容不变性校验用）
    before = snapshot(doc)

    print("[3/5] 识别文档结构并排版…")
    regions, _ = detect_regions(doc, rules)
    for r in regions:
        print(f"      区域 {r.kind}: 段落 {r.start}–{r.end - 1}")

    if args.no_toc:
        rules.generate_toc = False

    try:
        result = format_document(doc, rules, regions,
                                 remove_placeholder=args.replace_toc_placeholder)
    except Exception as e:  # noqa: BLE001
        print(f"[错误] 排版过程中出错：{e}", file=sys.stderr)
        return 1

    # 内容不变性校验（排版后）——默认严格：任何硬差异都拒绝输出
    print("[4/5] 内容不变性校验…")
    hard_diffs, soft_diffs = compare(before, snapshot(doc))
    if hard_diffs:
        print("      [警告] 发现内容差异（硬）：")
        for d in hard_diffs:
            print(f"        {d}")
        if not args.force:
            print("      [拒绝输出] 内容校验未通过，为防损坏文件已中止。"
                  "如确认差异是预期行为（例如 --replace-toc-placeholder 主动删占位），"
                  "请加 --force 明确放行。", file=sys.stderr)
            return 2
        print("      [--force] 已明确放行，将照常输出（请人工核对上述差异）。")
    else:
        print("      [OK] 正文、表格与脚注/批注文本零改动（仅格式变更）")
    for d in soft_diffs:
        print(f"      [提示] {d}")

    # 输出路径保护：不允许覆盖原稿
    out = Path(args.out) if args.out else draft_path.with_name(draft_path.stem + "_已排版.docx")
    if out.resolve() == draft_path.resolve():
        print("[错误] 输出路径与原稿相同，拒绝覆盖原稿。请用 -o 指定不同的输出路径。",
              file=sys.stderr)
        return 1

    try:
        doc.save(str(out))
    except PermissionError:
        print(f"[错误] 无法写入 {out}（文件可能正被 Word/WPS 占用，请先关闭）",
              file=sys.stderr)
        return 1
    except Exception as e:  # noqa: BLE001
        print(f"[错误] 保存失败：{e}", file=sys.stderr)
        return 1
    print(f"[5/5] 已输出：{out}")

    if args.report:
        rp = Path(args.report)
        try:
            rp.write_text(result.markdown(), encoding="utf-8")
            print(f"      修改报告：{rp}")
        except OSError as e:
            print(f"      [警告] 修改报告写入失败：{e}", file=sys.stderr)

    n_warn = sum(1 for c in result.changes if c.kind == "warning")
    print(f"\n完成！共 {len(result.changes)} 处修改（含 {n_warn} 条提醒）。")
    print("提示：用 Word 打开输出文件后，右键目录选择“更新域”即可生成目录与页码。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
