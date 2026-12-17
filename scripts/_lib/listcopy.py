# -*- coding: utf-8 -*-
"""
report-format —— 从格式源搬运"列表自动编号"。

解决什么问题（实测）
--------------------
格式源（模板）里有些段落用的是 **Word 自动编号**，而目标文档（未排版稿）
**只剩纯文本、编号丢了**。例如：

    模板：  （1）松散岩类孔隙潜水：        ← 手打
            基岩裂隙水：                  ← 段落带 numPr=1，自动显示"（2）"
    素材：  （1）松散岩类孔隙潜水：        ← 手打
            基岩裂隙水：                  ← 没有 numPr，编号丢失
    结果：  用户看到"（2）不见了"，误以为文字消失

做法
----
1. 从格式源里取出**所有带 `w:numPr` 的段落**，记录 `规范化文本 -> (编号定义, 级别)`；
2. 在目标文档里找**文本相同、且当前没有编号**的段落；
3. 把格式源的编号定义复制进目标的 numbering.xml（新 ID），并给这些段落挂上 numPr。

保守约束：只在**文本完全一致**且**目标段落本就没有编号**时才动手，
避免给无关段落加上编号。
"""
from __future__ import annotations

import copy
import re

from lxml import etree

from .ooxml import DocxPackage, StyleTable, q, para_text, parse_ppr
from . import autonum as A

_PPR_ORDER = (
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
)


def _norm(t: str) -> str:
    """规范化文本用于匹配：去掉所有空白。"""
    return re.sub(r"\s+", "", t or "")


def extract_source_numbering(src_path: str) -> dict:
    """{规范化文本: (abstractNum 元素, ilvl)} —— 格式源里带自动编号的段落。"""
    if not src_path:
        return {}
    try:
        pkg = DocxPackage(src_path)
        numroot = pkg.xml("word/numbering.xml")
    except (KeyError, FileNotFoundError, OSError):
        return {}
    abstract = {}
    for an in numroot.findall(q("abstractNum")):
        abstract[an.get(q("abstractNumId"))] = an
    num2abs = {}
    for n in numroot.findall(q("num")):
        ref = n.find(q("abstractNumId"))
        if ref is not None:
            num2abs[n.get(q("numId"))] = ref.get(q("val"))
    out = {}
    for p in pkg.body.iter(q("p")):
        pf = parse_ppr(p.find(q("pPr")))
        if not pf.num_id:
            continue
        t = _norm(para_text(p))
        if not t:
            continue
        an = abstract.get(num2abs.get(pf.num_id))
        if an is None:
            continue
        out.setdefault(t, (an, int(pf.ilvl or 0)))
    return out


def _add_numbering(root, an_src) -> int:
    """把一份 abstractNum 复制进目标 numbering.xml，返回新的 numId。"""
    aid = A._max_id(root, "abstractNum") + 1
    new = copy.deepcopy(an_src)
    new.set(q("abstractNumId"), str(aid))
    for tag in ("nsid", "tmpl"):          # 去掉原 ID，避免与源文档冲突
        for el in new.findall(q(tag)):
            new.remove(el)
    root.append(new)
    nid = A._max_id(root, "num") + 1
    num = etree.SubElement(root, q("num"))
    num.set(q("numId"), str(nid))
    etree.SubElement(num, q("abstractNumId")).set(q("val"), str(aid))
    A._reorder_numbering(root)
    return nid


def _set_numpr(p, num_id: int, ilvl: int):
    ppr = p.find(q("pPr"))
    if ppr is None:
        ppr = etree.Element(q("pPr"))
        p.insert(0, ppr)
    for old in ppr.findall(q("numPr")):
        ppr.remove(old)
    npr = etree.Element(q("numPr"))
    etree.SubElement(npr, q("ilvl")).set(q("val"), str(ilvl))
    etree.SubElement(npr, q("numId")).set(q("val"), str(num_id))
    ppr.append(npr)
    # 按 schema 顺序重排 pPr（numPr 必须排在 pStyle 之后、spacing 之前）
    have, extra = {}, []
    for ch in list(ppr):
        name = ch.tag.split("}")[-1]
        if name in _PPR_ORDER:
            have[name] = ch
        else:
            extra.append(ch)
    for ch in list(ppr):
        ppr.remove(ch)
    for name in _PPR_ORDER:
        if name in have:
            ppr.append(have.pop(name))
    for el in have.values():
        ppr.append(el)
    for el in extra:
        ppr.append(el)


def copy_list_numbering(pkg: DocxPackage, src_path: str, all_paras: list,
                        scope_from: int = 0) -> dict:
    """把格式源的列表编号补到目标文档里（按文本匹配）。"""
    mapping = extract_source_numbering(src_path)
    if not mapping:
        return {"applied": 0, "candidates": 0}
    # 目标文档常常**整个丢掉了 numbering.xml**，必须先把部件建起来
    root = A.ensure_numbering_root(pkg)

    cache: dict = {}
    applied = 0
    samples = []
    for it in all_paras:
        if it.index < scope_from:
            continue
        p = it.elem
        if p.tag != q("p"):
            continue
        if parse_ppr(p.find(q("pPr"))).num_id:      # 已有编号：不动
            continue
        t = _norm(it.text)
        if not t or t not in mapping:
            continue
        an, ilvl = mapping[t]
        key = an.get(q("abstractNumId"))
        if key not in cache:
            cache[key] = _add_numbering(root, an)
        _set_numpr(p, cache[key], ilvl)
        applied += 1
        if len(samples) < 6:
            samples.append((it.text or "").strip()[:26])
    if applied:
        pkg.mark_dirty("word/numbering.xml")
        pkg.mark_dirty("word/document.xml")
    return {"applied": applied, "candidates": len(mapping), "samples": samples}


# ------------------------------------------------- 手打编号并入自动编号列表

_LIST_PREFIX4 = re.compile(r"^\s*[（(]\s*(\d+)\s*[）)]")

# 往前找"上一项手打编号"时最多跳过多少个非编号段落（跳过的是该项的正文说明）
_LOOKBACK_MAX = 6


def _prev_para(p):
    """上一个**段落**兄弟（跳过书签/校对标记等中性元素）。"""
    n = p.getprevious()
    while n is not None and n.tag != q("p"):
        n = n.getprevious()
    return n


def _strip_leading(p, n: int) -> int:
    """从段落开头删掉 n 个字符（跨 run 也能删）。返回实际删除数。"""
    left = n
    for r in list(p.iter(q("r"))):
        if r.find(q("instrText")) is not None:
            continue
        for t in r.findall(q("t")):
            if left <= 0:
                break
            s = t.text or ""
            if not s:
                continue
            take = min(left, len(s))
            t.text = s[take:]
            left -= take
        if left <= 0:
            break
    return n - left


def _add_start_override(root, abstract_id: str, ilvl: int, start: int) -> int:
    """
    新建一个 `w:num`，指向同一份 abstractNum，但用 `w:startOverride` 把起点改掉。

    为什么不直接改 abstractNum 的 `w:start`：abstractNum 是**共享**的，
    改它会波及其它用到同一份编号定义的列表（实测隐患）。
    """
    nid = A._max_id(root, "num") + 1
    num = etree.Element(q("num"))
    num.set(q("numId"), str(nid))
    etree.SubElement(num, q("abstractNumId")).set(q("val"), str(abstract_id))
    ov = etree.SubElement(num, q("lvlOverride"))
    ov.set(q("ilvl"), str(ilvl))
    etree.SubElement(ov, q("startOverride")).set(q("val"), str(start))
    root.append(num)
    A._reorder_numbering(root)
    return nid


def unify_typed_numbering(pkg: DocxPackage, all_paras: list,
                          scope_from: int = 0) -> dict:
    """
    把"手打的同序列编号"并入紧邻其后的**自动编号**列表，统一编号机制。

    需求来源（用户实测）
    --------------------
    「（1）松散岩类孔隙潜水：没有自动编号，（2）基岩裂隙水：自动编号了，请统一」

    做法：自动编号项显示「（2）」时，若它前一段是**手打的「（1）」**且本身没有编号，
    就把手打前缀从文本里去掉、挂上同一个编号定义，并用 `startOverride` 把这一份
    列表的起点改成手打项的值。这样两段就是**同一个真正的列表**：
      * 显示不变（仍是「（1）」「（2）」）；
      * 机制一致（都是 Word 自动编号）；
      * 后续插入/删除条目，编号会自动重排。
    往前可以连续并入多项（手打（1）（2）…后面跟自动（3）也能整段接上）。
    """
    from .listnum import ListNumbering
    try:
        root = pkg.xml("word/numbering.xml")
    except KeyError:
        return {"adopted": 0}

    num2abs = {}
    for n in root.findall(q("num")):
        ref = n.find(q("abstractNumId"))
        if ref is not None:
            num2abs[n.get(q("numId"))] = ref.get(q("val"))

    ln = ListNumbering(pkg)
    adopted = []
    samples = []
    for it in all_paras:
        if it.index < scope_from:
            continue
        p = it.elem
        if p.tag != q("p"):
            continue
        pf = parse_ppr(p.find(q("pPr")))
        if not pf.num_id:
            continue
        ilvl = int(pf.ilvl or 0)
        _snap = {kk: dict(vv) for kk, vv in ln.counters.items()}
        shown = ln.advance(pf.num_id, ilvl)
        m = re.match(r"^\s*[（(]\s*(\d+)\s*[）)]\s*$", shown or "")
        if not m:
            continue
        k = int(m.group(1))
        if k <= 1:
            continue
        # 往前收集"手打的同序列编号"段落。
        # 关键：**不能只看紧邻的前一段** —— 实测这一项的正文说明就夹在中间：
        #     （1）松散岩类孔隙潜水：
        #     主要赋存于斜坡表层残坡积土和全风化岩层中……   ← 正文说明
        #     基岩裂隙水：                                 ← 自动编号，显示（2）
        # 所以允许跳过少量"不是编号项的段落"，但编号值必须严格接续
        # （k-1、k-2…）；找不到就放弃，绝不把无关段落卷进来。
        chain = []
        node = p
        want = k - 1
        skipped = 0
        while want >= 1 and skipped <= _LOOKBACK_MAX:
            prev = _prev_para(node)
            if prev is None or parse_ppr(prev.find(q("pPr"))).num_id:
                break
            mm = _LIST_PREFIX4.match(para_text(prev))
            if mm and int(mm.group(1)) == want:
                chain.append((prev, mm))
                want -= 1
                node = prev
                skipped = 0
                continue
            node = prev
            skipped += 1
        if not chain:
            continue
        # 这一段已被并进新列表：原编号定义的计数器不该为它前进，回滚
        ln.counters.clear()
        ln.counters.update(_snap)
        aid = num2abs.get(pf.num_id)
        if aid is None:
            continue
        start = k - len(chain)
        new_id = _add_start_override(root, aid, ilvl, start)
        _set_numpr(p, new_id, ilvl)
        for prev, mm in chain:
            _strip_leading(prev, mm.end())
            _set_numpr(prev, new_id, ilvl)
            adopted.append(para_text(prev).strip()[:24])
            if len(samples) < 6:
                samples.append(para_text(prev).strip()[:24])

    if adopted:
        pkg.mark_dirty("word/numbering.xml")
        pkg.mark_dirty("word/document.xml")
    return {"adopted": len(adopted), "samples": samples,
            "texts": adopted}
