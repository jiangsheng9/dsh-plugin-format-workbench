# -*- coding: utf-8 -*-
"""
report-format —— 单位上标 / 地层代号下标补正。

需求来源
--------
素材文档里面积/体积单位写成了 `m2`、`km2`、`m3`（数字是**正体**），
而格式源（模板）里这些数字是**上标**。实测对比：

    格式源  上标 run 数 = 50     ← m2 / m3 的 2、3 是上标
    待排版  上标 run 数 = 0      ← 素材本身丢了上标

所以这是**素材缺陷**，不是排版过程丢的；本模块按规则把它补回来。
同理，地层代号 `J3g`（上侏罗统高坞组）的 `3` 应当是**下标**。

为什么必须逐 run 处理（实测 bug）
---------------------------------
早期实现是"整段重排"：把段落纯文本取出、按正则切开、再重建整段的 run。
为此它必须先判断 `paragraph_is_plain()`，**只要段落里有域就整段跳过**。
于是这类写法全部漏掉：

    勘查区…雨季排水量约0.03m3/s（照片2-1~2-2）。
                            ^^^^ 未上标      ^^^^^^ 交叉引用域

含 `照片X-Y` / `图X-Y` 交叉引用的段落非常多，实测 35 处 `m2/m3` 里漏了 6 处；
还有一处是 run 里夹了 `w:softHyphen`（软连字符）也被判为"不干净"而跳过。

现在改为**只拆包含目标字符的那一个 run**（在它前后各插入一个克隆 run），
域、图片、软连字符、复杂字段一概不碰 —— 文本内容一个字符都不会变。
"""
from __future__ import annotations

import copy
import re

from lxml import etree

from .ooxml import q, para_text

# 面积/体积单位 + 上标数字（长的单位优先匹配，避免 km2 被当成 m2）。
# 前面**只排除字母**：`600m3`、`0.15km2` 这类"数字紧跟单位"必须能匹配；
# 排除字母是为了不把 `Dam2` 之类误判。后面排除字母和数字。
UNIT_RE = re.compile(r"(?<![A-Za-z])(km|hm|dm|cm|mm|m)([23])(?![0-9A-Za-z])")

# 地层代号：大写代号字母 + 年代数字 + **小写组名首字母**，如 J3g、Q4e、T2b。
# 必须带小写后缀才算，否则会把编号误伤 —— 实测同一份报告里
# `推测滑面C1`、`推测滑面B1` 是**滑面编号**（C/B 也是地层代号字母），
# 它们后面跟的是"（""为""处于"等，没有小写后缀，因此不会被匹配。
STRAT_SUFFIX_RE = re.compile(r"(?<![A-Za-z0-9])([QJKTDPSCOZNE])([1-4])(?=[a-z])")
# 括号里只有"代号+数字"的（如「（Q4）」）也可判定为地层代号 —— 但**必须**在
# 全角括号内，且括号里没有别的字符，避免误伤。
STRAT_PAREN_RE = re.compile(r"（([QJKTDPSCOZNE])([1-4])）")

# rPr 里 vertAlign 的 schema 位置（它排在 lang / eastAsianLayout 之前）
_AFTER_VERTALIGN = ("rtl", "cs", "em", "lang", "eastAsianLayout",
                    "specVanish", "oMath")

_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# 可以安全拆分的 run：除了 rPr 就只有**一个** w:t
_OK_RUN_CHILDREN = (q("rPr"), q("t"))


def _with_vert(rpr, vert: str):
    """复制一份 rPr，并把"上标/下标"设成 vert。"""
    new = copy.deepcopy(rpr) if rpr is not None else etree.Element(q("rPr"))
    for old in new.findall(q("vertAlign")):
        new.remove(old)
    va = etree.Element(q("vertAlign"))
    va.set(q("val"), vert)
    idx = len(new)
    for i, ch in enumerate(new):
        if ch.tag.split("}")[-1] in _AFTER_VERTALIGN:
            idx = i
            break
    new.insert(idx, va)
    return new


def _run_vert(r) -> str:
    rpr = r.find(q("rPr"))
    if rpr is None:
        return ""
    va = rpr.find(q("vertAlign"))
    return (va.get(q("val")) or "") if va is not None else ""


def _set_text(t, text: str):
    t.text = text
    if text[:1].isspace() or text[-1:].isspace():
        t.set(_XML_SPACE, "preserve")
    elif t.get(_XML_SPACE) is not None:
        del t.attrib[_XML_SPACE]


def _text_nodes(p):
    """
    按文档顺序返回可安全拆分的 `[(run, w:t), ...]`。

    排除：域指令 run（`w:instrText`）、修订删除内容（`w:del`）、
    以及一个 run 里带 `w:br` / `w:tab` / 多个 `w:t` 的复杂 run ——
    拆这些 run 会改变非文本内容，得不偿失。
    """
    out = []
    for r in p.iter(q("r")):
        if r.find(q("instrText")) is not None:
            continue
        anc = r.getparent()
        dead = False
        while anc is not None and anc is not p:
            if anc.tag == q("del"):
                dead = True
                break
            anc = anc.getparent()
        if dead:
            continue
        for ch in r:
            if ch.tag not in _OK_RUN_CHILDREN:
                break
        else:
            ts = r.findall(q("t"))
            if len(ts) == 1:
                out.append((r, ts[0]))
    return out


def _mark_span(p, start: int, end: int, vert: str) -> int:
    """
    把段落纯文本里 `[start, end)` 这段字符设为上标/下标。返回改动处数（0/1）。

    做法：**只拆包含目标字符的那一个 run** —— 在它前后各插入一个克隆 run，
    本 run 只留目标字符并挂上 vertAlign。段落文本（`para_text`）因此保持不变，
    于是多个区间可以按同一套全局偏移依次处理，每轮重新取一次节点即可。
    """
    nodes = _text_nodes(p)
    if not nodes:
        return 0
    starts, pos = [], 0
    for _r, t in nodes:
        starts.append(pos)
        pos += len(t.text or "")
    if start < 0 or start >= pos:
        return 0
    i = max(j for j in range(len(nodes)) if starts[j] <= start)
    r, t = nodes[i]
    txt = t.text or ""
    off = start - starts[i]
    take = min(end - start, len(txt) - off)
    if take <= 0:
        return 0
    if _run_vert(r) == vert:
        return 0                      # 已经是目标样式：不重复处理
    before, mid, after = txt[:off], txt[off:off + take], txt[off + take:]
    rpr = r.find(q("rPr"))
    if before:
        rb = copy.deepcopy(r)
        _set_text(rb.find(q("t")), before)
        r.addprevious(rb)
    if after:
        ra = copy.deepcopy(r)
        _set_text(ra.find(q("t")), after)
        r.addnext(ra)
    _set_text(t, mid)
    new_rpr = _with_vert(rpr, vert)
    if rpr is not None:
        r.remove(rpr)
    r.insert(0, new_rpr)
    return 1


def _mark_all(p, spans, vert: str) -> int:
    n = 0
    for s, e in sorted(spans):
        n += _mark_span(p, s, e, vert)
    return n


def _run(all_paras, scope_from, scan, vert, samples_wanted=False):
    fixed = paras = 0
    samples = []
    for it in all_paras:
        if it.index < scope_from:
            continue
        p = it.elem
        if p.tag != q("p"):
            continue
        text = para_text(p)
        if not text:
            continue
        spans = scan(text)
        if not spans:
            continue
        k = _mark_all(p, spans, vert)
        if k:
            fixed += k
            paras += 1
            if samples_wanted and len(samples) < 6:
                samples.append(text.strip()[:30])
    out = {"fixed": fixed, "paragraphs": paras}
    if samples_wanted:
        out["samples"] = samples
    return out


def superscript_units(all_paras: list, scope_from: int = 0) -> dict:
    """范围内：把 `m2`/`m3`/`km2`… 里的数字改成上标。"""
    return _run(all_paras, scope_from,
                lambda t: [m.span(2) for m in UNIT_RE.finditer(t)],
                "superscript")


def subscript_stratigraphy(all_paras: list, scope_from: int = 0) -> dict:
    """范围内：把地层代号 `J3g` 里的年代数字改成下标。"""
    def scan(t):
        spans = [m.span(2) for m in STRAT_SUFFIX_RE.finditer(t)]
        spans += [m.span(2) for m in STRAT_PAREN_RE.finditer(t)]
        return spans
    return _run(all_paras, scope_from, scan, "subscript", samples_wanted=True)
