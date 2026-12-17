# -*- coding: utf-8 -*-
"""
report-format —— 图片规范化。

需求：**图片要嵌入式、所在段落居中、无首行缩进。**

真实素材的两种图片格式（都实测过）
----------------------------------
* **VML（`w:pict` + `v:shape`）** —— .doc 转换稿几乎都是这种。判定浮动看
  `v:shape/@style` 里有没有 `position:absolute`；实测某 78MB 报告 29 张图里
  **7 张是 absolute 浮动**，其余 22 张本来就是内联。
* **DrawingML（`w:drawing` + `wp:anchor`/`wp:inline`）** —— 新一点的 Word 文档。

处理规则（保守，宁可少动）
--------------------------
1) VML：**只动"真的是图片"且"确实是浮动"的 shape** ——
   必须同时满足 `v:imagedata` 带 `r:id`（或 `o:relid`）且 style 含
   `position:absolute`。`w:rect`、没有图片引用的形状（常用于文本框/边框）
   一律不碰，否则会把版面改坏。
2) DrawingML：`wp:anchor` → `wp:inline`，保留尺寸与图形内容。
3) 含图段落：居中 + 首行缩进 0 + 左缩进 0。
"""
from __future__ import annotations

import copy
import re

from lxml import etree

from .ooxml import DocxPackage, q

WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def wpq(tag: str) -> str:
    return "{%s}%s" % (WP, tag)


def _vt(tag: str) -> str:
    return "{%s}%s" % (V, tag)


# 浮动定位相关的 style 声明，全部去掉后 VML 形状即随文字内联排布
_FLOAT_KEYS = (
    "position", "left", "top", "right", "bottom", "float",
    "margin-left", "margin-top", "margin-right", "margin-bottom",
    "z-index", "flip", "mso-width-relative", "mso-height-relative",
    "mso-position-horizontal", "mso-position-horizontal-relative",
    "mso-position-vertical", "mso-position-vertical-relative",
    "mso-wrap-style", "mso-wrap-distance-left", "mso-wrap-distance-top",
    "mso-wrap-distance-right", "mso-wrap-distance-bottom",
    "mso-next-textbox", "v-text-anchor",
)


def _strip_floating(style: str) -> str:
    out = []
    for part in (style or "").split(";"):
        if not part.strip():
            continue
        key = part.split(":", 1)[0].strip().lower()
        if key in _FLOAT_KEYS:
            continue
        out.append(part.strip())
    return ";".join(out) + (";" if out else "")


# pPr 子元素必须遵守的 schema 顺序（只列常用的，其余按出现顺序追加到末尾）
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


def _mk(tag, **attrs):
    el = etree.Element(q(tag))
    for k, v in attrs.items():
        el.set(q(k), str(v))
    return el


def _rebuild_ppr(p, overrides: dict):
    """按 schema 顺序重建 pPr，并把 overrides 里的元素放到位。"""
    ppr = p.find(q("pPr"))
    if ppr is None:
        ppr = etree.Element(q("pPr"))
        p.insert(0, ppr)
    keep: dict = {}
    extra = []
    for ch in list(ppr):
        name = ch.tag.split("}")[-1]
        if name in overrides:
            continue
        if name in _PPR_ORDER and name not in keep:
            keep[name] = ch
        else:
            extra.append(ch)
    for name, el in overrides.items():
        keep[name] = el
    for ch in list(ppr):
        ppr.remove(ch)
    for name in _PPR_ORDER:
        if name in keep:
            ppr.append(keep.pop(name))
    for el in keep.values():
        ppr.append(el)
    for el in extra:
        ppr.append(el)


def has_picture(p) -> bool:
    """段落里是否有**真正的图片**（不是矩形框之类的形状）。"""
    for sh in p.iter(_vt("shape")):
        idt = sh.find(_vt("imagedata"))
        if idt is not None and (idt.get("{%s}id" % R_NS) or idt.get("{%s}relid" % O)):
            return True
    for d in p.iter(q("drawing")):
        if d.find(wpq("anchor")) is not None or d.find(wpq("inline")) is not None:
            return True
    return False


def _anchor_to_inline(anchor):
    """把一个 <wp:anchor> 就地转成 <wp:inline>，保留尺寸与图形内容。"""
    inline = etree.Element(wpq("inline"))
    for k in ("distT", "distB", "distL", "distR"):
        v = anchor.get(k)
        if v is not None:
            inline.set(k, v)
    for tag in ("extent", "effectExtent", "docPr", "cNvGraphicFramePr"):
        el = anchor.find(wpq(tag))
        if el is not None:
            inline.append(copy.deepcopy(el))
    graphic = anchor.find("{%s}graphic" % A)
    if graphic is not None:
        inline.append(copy.deepcopy(graphic))
    return inline


def normalize_images(all_paras: list, scope_from: int = 0) -> dict:
    """
    范围内：浮动图片转嵌入式；含图段落居中且无缩进。

    返回 {vml_converted, vml_skipped, drawing_converted, centered, paragraphs}
    """
    res = {"vml_converted": 0, "vml_skipped": 0, "drawing_converted": 0,
           "centered": 0, "paragraphs": 0}
    for it in all_paras:
        if it.index < scope_from:
            continue
        p = it.elem
        if not has_picture(p):
            continue
        res["paragraphs"] += 1

        # 1) VML 浮动形状 -> 内联
        for sh in list(p.iter(_vt("shape"))):
            idt = sh.find(_vt("imagedata"))
            if idt is None or not (idt.get("{%s}id" % R_NS) or idt.get("{%s}relid" % O)):
                continue                      # 不是图片（矩形/文本框等），不碰
            style = sh.get("style") or ""
            if "position:absolute" not in style.lower():
                continue                      # 本来就是内联
            sh.set("style", _strip_floating(style))
            res["vml_converted"] += 1

        # 2) DrawingML 浮动 -> 内联
        for d in p.iter(q("drawing")):
            for anchor in list(d.findall(wpq("anchor"))):
                d.replace(anchor, _anchor_to_inline(anchor))
                res["drawing_converted"] += 1

        # 3) 段落居中 + 无缩进
        ind = _mk("ind", firstLine="0", firstLineChars="0", left="0", leftChars="0")
        jc = _mk("jc", val="center")
        _rebuild_ppr(p, {"ind": ind, "jc": jc})
        res["centered"] += 1
    return res
