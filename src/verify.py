"""内容不变性校验 —— 排版前后对比，确保"只改格式、不改内容"。

原理：在排版前对草稿做文本快照（主体段落 + 表格单元格 + 脚注/尾注/批注
+ 页眉页脚），排版后再次快照并逐段对比。

分级：
  - 硬差异（hard）：主体段落、表格、脚注/尾注/批注 文本增删改 —— 直接触发
    拒绝输出（main.py 默认严格模式）。
  - 软差异（soft）：页眉页脚变化 —— 工具设置页码/页眉属预期行为，仅提示，
    不阻断输出；但若变化来自工具未声称的路径，提示可帮助人工核对。

工具自身插入的 TOC 域段落（含占位提示文本）作为已知例外剔除。
"""
from __future__ import annotations

from collections import Counter
from typing import Dict, List, Tuple

from docx import Document
from docx.oxml.ns import qn

# 工具插入的 TOC 域段落里的提示文本（唯一允许"新增"的内容）
TOC_PLACEHOLDER_TEXT = "（右键此处选择“更新域”以生成目录）"


def _para_text(p_el) -> str:
    """段落 XML 元素的全部文本（含文本框内文本）"""
    return "".join(t.text or "" for t in p_el.iter(qn("w:t")))


def _table_texts(tbl_el) -> List[str]:
    """表格单元格内全部非空段落文本（保留原始空白，首尾空格变化可检出）"""
    out: List[str] = []
    for cell in tbl_el.iter(qn("w:tc")):
        for p in cell.iter(qn("w:p")):
            s = _para_text(p)
            if s.strip():
                out.append(s)
    return out


def _part_texts(doc: Document, reltype_suffix: str) -> List[str]:
    """从主文档关联 part（脚注/尾注/批注/页眉/页脚）提取全部非空 w:t 文本。

    通过 part.rels 只读访问，不创建新 part（避免快照本身改动文档）。
    """
    out: List[str] = []
    for rel in doc.part.rels.values():
        rt = rel.reltype or ""
        if not rt.endswith(reltype_suffix):
            continue
        part = rel.target_part
        if part is None:
            continue
        try:
            xml_el = part._element
        except Exception:  # noqa: BLE001 —— part 解析失败不应拖垮校验
            continue
        for t in xml_el.iter(qn("w:t")):
            s = (t.text or "").strip()
            if s:
                out.append(s)
    return out


def snapshot(doc: Document) -> Dict[str, object]:
    """提取文档文本快照。

    返回：
      body        —— 主体段落文本（含文本框内容），按文档顺序
      tables      —— 表格单元格文本，按文档顺序
      hard_parts  —— {footnotes, endnotes, comments} 三类不可变内容的文本
      headers     —— 页眉文本（软差异）
      footers     —— 页脚文本（软差异）
    """
    body: List[str] = []
    tables: List[str] = []
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            s = _para_text(el)
            if s.strip():
                body.append(s)  # 保留原始文本（含首尾空白）
        elif el.tag == qn("w:tbl"):
            tables.extend(_table_texts(el))
    return {
        "body": body,
        "tables": tables,
        "hard_parts": {
            "footnotes": _part_texts(doc, "/footnotes"),
            "endnotes": _part_texts(doc, "/endnotes"),
            "comments": _part_texts(doc, "/comments"),
        },
        "headers": _part_texts(doc, "/header"),
        "footers": _part_texts(doc, "/footer"),
    }


def _diff_multiset(a: List[str], b: List[str], label: str, limit: int = 6) -> List[str]:
    """对比两个文本多重集，返回差异描述列表"""
    if a == b:
        return []
    diffs = [f"【严重】{label}文本不一致：{len(a)} 条 → {len(b)} 条"]
    ca, cb = Counter(a), Counter(b)
    shown = 0
    for k in sorted(set(ca) | set(cb), key=str):
        if ca[k] != cb[k]:
            diffs.append(f"  {label}『{k[:40]}』：排版前 {ca.get(k, 0)} 次 → 排版后 {cb.get(k, 0)} 次")
            shown += 1
            if shown >= limit:
                diffs.append(f"  …（其余省略，共 {len(set(ca) | set(cb))} 个差异项）")
                break
    return diffs


def compare(before: Dict[str, object], after: Dict[str, object]) -> Tuple[List[str], List[str]]:
    """对比两份快照，返回 (硬差异列表, 软差异列表)。空硬差异列表 = 正文内容未变。

    规则：
      - 主体段落：剔除工具新增的 TOC 占位段后，按顺序逐段对比（硬）
      - 表格、脚注/尾注/批注：顺序对比（硬）
      - 页眉页脚：顺序对比（软）
    """
    hard: List[str] = []
    soft: List[str] = []

    def clean(items: List[str]) -> List[str]:
        return [t for t in items if t != TOC_PLACEHOLDER_TEXT]

    b_body, a_body = clean(before["body"]), clean(after["body"])
    if b_body != a_body:
        hard.append(f"【严重】主体段落文本不一致：{len(b_body)} 段 → {len(a_body)} 段")
        cb, ca = Counter(b_body), Counter(a_body)
        shown = 0
        for k in sorted(set(cb) | set(ca), key=str):
            if cb[k] != ca[k]:
                hard.append(f"  段落『{k[:40]}』：排版前 {cb.get(k, 0)} 次 → 排版后 {ca.get(k, 0)} 次")
                shown += 1
                if shown >= 6:
                    hard.append("  …（其余省略）")
                    break

    if before["tables"] != after["tables"]:
        hard.extend(_diff_multiset(before["tables"], after["tables"], "表格单元格"))

    bp, ap = before.get("hard_parts", {}), after.get("hard_parts", {})
    for key in ("footnotes", "endnotes", "comments"):
        if bp.get(key) != ap.get(key):
            hard.extend(_diff_multiset(bp.get(key, []), ap.get(key, []), key))

    if before.get("headers") != after.get("headers"):
        soft.append("页眉文本有变化（工具设置页眉时属预期；否则请人工核对）")
    if before.get("footers") != after.get("footers"):
        soft.append("页脚文本有变化（工具插入页码时属预期；否则请人工核对）")

    return hard, soft


def verify_document(doc: Document, before: Dict[str, object]) -> Tuple[List[str], List[str]]:
    """便捷入口：传入排版后的 doc 与排版前的快照，返回 (硬差异, 软差异)"""
    return compare(before, snapshot(doc))
