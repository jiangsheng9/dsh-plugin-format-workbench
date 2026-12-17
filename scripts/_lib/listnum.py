# -*- coding: utf-8 -*-
"""
report-format —— 自动编号（`w:numPr`）的**显示编号**推算。

为什么需要它（实测踩坑）
------------------------
`.doc` 转换稿里的章节编号常常**不是文本**，而是 Word 的自动编号（`w:numPr`）。
`para_text()` 取不到这种编号，于是角色判定里"父级编号是否点分数字"这条规则失效：

    3.5 工程地质条件        <- 文本其实是"工程地质条件"，"3.5" 来自自动编号
    岩土体类型、组合及其…      <- 正文
    1、岩体                <- 被判成三级标题（应为列表项/正文）

本模块按 OOXML 的列表规则**模拟出每个段落实际显示的编号**
（计数器递进 + 深层重置 + `lvlText` 占位符替换 + 各种 numFmt 的中文/字母/罗马数字），
供角色判定使用。
"""
from __future__ import annotations

from .ooxml import q

_CN_DIGITS = "零一二三四五六七八九"


def cn_number(n: int) -> str:
    """1 -> 一，10 -> 十，11 -> 十一，21 -> 二十一（Word 的 chineseCounting）。"""
    if n <= 0:
        return str(n)
    if n < 10:
        return _CN_DIGITS[n]
    if n == 10:
        return "十"
    if n < 20:
        return "十" + _CN_DIGITS[n - 10]
    if n < 100:
        s = _CN_DIGITS[n // 10] + "十"
        return s + (_CN_DIGITS[n % 10] if n % 10 else "")
    return str(n)


_ROMAN = ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"),
          (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"),
          (5, "v"), (4, "iv"), (1, "i"))


def roman_number(n: int) -> str:
    out = []
    for v, s in _ROMAN:
        while n >= v:
            out.append(s)
            n -= v
    return "".join(out)


def fmt_number(n: int, numfmt: str) -> str:
    f = (numfmt or "decimal").strip()
    if f in ("decimal", "decimalZero"):
        return str(n)
    if f == "chineseCounting" or f == "chineseCountingThousand":
        return cn_number(n)
    if f == "lowerLetter":
        return chr(ord("a") + (n - 1) % 26)
    if f == "upperLetter":
        return chr(ord("A") + (n - 1) % 26)
    if f == "lowerRoman":
        return roman_number(n)
    if f == "upperRoman":
        return roman_number(n).upper()
    if f in ("none", "bullet"):
        return ""
    return str(n)


class ListNumbering:
    """按文档顺序推进列表计数器，算出每个段落"实际显示的编号"。"""

    def __init__(self, pkg):
        self.levels: dict = {}        # numId -> [lvl dict, ...]
        self.counters: dict = {}      # numId -> {ilvl: 当前值}
        try:
            root = pkg.xml("word/numbering.xml")
        except KeyError:
            return
        abstract = {}
        for an in root.findall(q("abstractNum")):
            aid = an.get(q("abstractNumId"))
            lv = {}
            for l in an.findall(q("lvl")):
                try:
                    i = int(l.get(q("ilvl")) or 0)
                except ValueError:
                    continue
                d = l.find(q("lvlText"))
                nf = l.find(q("numFmt"))
                st = l.find(q("start"))
                rst = l.find(q("lvlRestart"))
                lv[i] = {
                    "text": d.get(q("val")) if d is not None else "%1",
                    "fmt": nf.get(q("val")) if nf is not None else "decimal",
                    "start": int(st.get(q("val"))) if st is not None
                             and (st.get(q("val")) or "").lstrip("-").isdigit() else 1,
                    "restart": int(rst.get(q("val"))) if rst is not None
                               and (rst.get(q("val")) or "").lstrip("-").isdigit() else None,
                }
            abstract[aid] = lv
        for num in root.findall(q("num")):
            nid = num.get(q("numId"))
            ref = num.find(q("abstractNumId"))
            aid = ref.get(q("val")) if ref is not None else None
            lv = dict(abstract.get(aid) or {})
            for ov in num.findall(q("lvlOverride")):      # 覆盖起始值
                try:
                    i = int(ov.get(q("ilvl")) or 0)
                except ValueError:
                    continue
                so = ov.find(q("startOverride"))
                if so is not None and (so.get(q("val")) or "").lstrip("-").isdigit():
                    lv.setdefault(i, {"text": "%1", "fmt": "decimal",
                                      "start": 1, "restart": None})
                    lv[i] = dict(lv[i], start=int(so.get(q("val"))))
            self.levels[nid] = lv

    def advance(self, num_id: str, ilvl) -> str:
        """
        让 (num_id, ilvl) 处的段落"出现一次"，返回它显示的编号文本。
        """
        if not num_id or num_id not in self.levels:
            return ""
        lv = self.levels[num_id]
        try:
            i = int(ilvl or 0)
        except (TypeError, ValueError):
            i = 0
        c = self.counters.setdefault(num_id, {})
        base = lv.get(i, {}).get("start", 1)
        c[i] = c.get(i, base - 1) + 1
        for deeper in [k for k in list(c) if k > i]:       # 深层重置
            del c[deeper]
        text = lv.get(i, {}).get("text") or "%1"
        for k in range(9):
            ph = "%%%d" % (k + 1)
            if ph in text:
                val = c.get(k, lv.get(k, {}).get("start", 1))
                text = text.replace(ph, fmt_number(val, lv.get(k, {}).get("fmt", "decimal")))
        return text.strip()
