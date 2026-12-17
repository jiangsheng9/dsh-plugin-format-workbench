# -*- coding: utf-8 -*-
"""
report-format —— 把规范写回 docx。

两个关键设计（都对错版文档负责）
--------------------------------
1) **始终"清直接格式 + 套样式"**，不逐段写死格式。
   源文档段落上残留的"仿宋/二号/加粗"优先级**高于样式**，不清掉的话
   套了样式也等于没排版。这也是输出文档能被继续编辑且保持一致的前提。

2) **只清"与规范冲突"的那几个字符属性**（rFonts/sz/szCs/b/bCs/i/iCs/color），
   保留 vertAlign（上标，脚注/图号引用）、rStyle（字符样式、超链接）、
   u（下划线）、highlight 等 —— 一刀切删 rPr 会把上标和图号引用弄坏。

另外必须保住两样东西，否则会把文档改坏：
   * `w:sectPr`（分节符/页面设置）就藏在某个段落的 `w:pPr` 里，删了就丢页面设置；
   * `w:numPr`（自动编号）删了列表编号就没了。两者都原样搬过去。
"""
from __future__ import annotations

import copy
import os
import re
from typing import Optional

from lxml import etree

from .ooxml import DocxPackage, StyleTable, q, NS, W, para_text
from . import roles as R
from . import autonum as A
from . import images as IMG
from . import units as U
from . import listcopy as LC
from . import numbering as NUM

# 会被"清除"的字符级属性（规范管得到的那几个）
STRIP_RUN_TAGS = tuple(q(t) for t in
                       ("rFonts", "sz", "szCs", "b", "bCs", "i", "iCs", "color"))
# 段落 pPr 里必须原样保留的子元素
KEEP_PPR_TAGS = (q("numPr"), q("sectPr"))

# pPr 子元素必须遵守的 schema 顺序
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

NSMAP = {"w": W}


def _toc_entry_key(text: str) -> str:
    """目录条目的“标题部分”键：去空白、去末尾页码。"""
    t = re.sub(r"[\s\u3000]+", "", text or "")
    return re.sub(r"\d+$", "", t)


# ---------------------------------------------------------------- XML 工具

def _mk(tag: str, **attrs):
    el = etree.Element(q(tag))
    for k, v in attrs.items():
        el.set(q(k), str(v))
    return el


def _int(v, scale) -> str:
    return str(int(round(float(v) * scale)))


def _tabs_from_spec(tabs) -> list:
    """把 spec 里的制表位字典列表（{val,leader,pos}）转成 w:tab 元素。"""
    out = []
    for t in tabs or []:
        if not isinstance(t, dict):
            continue
        el = etree.Element(q("tab"))
        for k, v in t.items():
            if v is not None:
                el.set(q(k), str(v))
        out.append(el)
    return out


def _build_ppr(d: dict, style_name: Optional[str] = None,
               outline_level: Optional[int] = None):
    """按 OOXML schema 的元素顺序构造 <w:pPr>。"""
    ppr = etree.Element(q("pPr"))

    rule, val = d.get("line_rule"), d.get("line_value")
    sb, sa = d.get("space_before_pt"), d.get("space_after_pt")
    sbl, sal = d.get("space_before_lines"), d.get("space_after_lines")
    if (rule or val is not None or sb is not None or sa is not None
            or sbl is not None or sal is not None):
        sp = _mk("spacing")
        if val is not None and rule:
            if rule == "auto":
                sp.set(q("line"), _int(val, 240))
                sp.set(q("lineRule"), "auto")
            else:
                sp.set(q("line"), _int(val, 20))
                sp.set(q("lineRule"), rule)
        if sbl is not None:
            sp.set(q("beforeLines"), _int(sbl, 100))
        if sb is not None:
            sp.set(q("before"), _int(sb, 20))
        if sal is not None:
            sp.set(q("afterLines"), _int(sal, 100))
        if sa is not None:
            sp.set(q("after"), _int(sa, 20))
        ppr.append(sp)

    first = d.get("first_line_indent_chars")
    if first is None:
        first = d.get("first_line_indent_pt")
        first_is_pt = True
    else:
        first_is_pt = False
    hang = d.get("hanging_indent_chars")
    left = d.get("left_indent_chars")

    if hang or first is not None or left is not None:
        ind = _mk("ind")
        if hang:
            ind.set(q("hangingChars"), _int(hang, 100))
        elif first is not None:
            if first_is_pt:
                ind.set(q("firstLine"), _int(first, 20))
            else:
                # 字符值是权威表达；显式 0 时同时写磅值 0，
                # 因为"零字符缩进"在继承规则里不覆盖磅值缩进。
                ind.set(q("firstLineChars"), _int(first, 100))
                if not first:
                    ind.set(q("firstLine"), "0")
        if left is not None:
            ind.set(q("leftChars"), _int(left, 100))
            if not left:
                ind.set(q("left"), "0")
        ppr.append(ind)

    if d.get("align"):
        ppr.append(_mk("jc", val=d["align"]))
    if outline_level is not None:
        ppr.append(_mk("outlineLvl", val=int(outline_level)))
    return ppr


def _build_rpr(d: dict):
    """按 OOXML schema 的元素顺序构造 <w:rPr>。"""
    rpr = etree.Element(q("rPr"))
    cn, en = d.get("cn_font"), d.get("en_font")
    if cn or en:
        rf = _mk("rFonts")
        if en:
            rf.set(q("ascii"), en)
            rf.set(q("hAnsi"), en)
        if cn:
            rf.set(q("eastAsia"), cn)
        rpr.append(rf)
    if d.get("bold") is True:
        rpr.append(_mk("b"))
    elif d.get("bold") is False:
        rpr.append(_mk("b", val="0"))
    if d.get("italic") is True:
        rpr.append(_mk("i"))
    elif d.get("italic") is False:
        rpr.append(_mk("i", val="0"))
    if d.get("size_pt"):
        half = _int(d["size_pt"], 2)
        rpr.append(_mk("sz", val=half))
        rpr.append(_mk("szCs", val=half))
    return rpr


def _ensure_styles(pkg: DocxPackage):
    """拿到 styles.xml 根节点；若文档没有，就补一个最小可用的。"""
    root = pkg.styles_root
    if root is not None:
        return root
    root = etree.Element(q("styles"), nsmap=NSMAP)
    normal = etree.SubElement(root, q("style"))
    normal.set(q("type"), "paragraph")
    normal.set(q("default"), "1")
    normal.set(q("styleId"), "Normal")
    normal.append(_mk("name", val="Normal"))
    pkg.parts["word/styles.xml"] = etree.tostring(root, xml_declaration=True,
                                                 encoding="UTF-8", standalone=True)
    pkg.order.append("word/styles.xml")
    pkg._xml["word/styles.xml"] = root
    _register_styles_part(pkg)
    return root


def _register_styles_part(pkg: DocxPackage):
    """把新增的 styles.xml 登记到 [Content_Types].xml 与文档关系里。"""
    try:
        ct = pkg.xml("[Content_Types].xml")
        ct_part = "[Content_Types].xml"
    except KeyError:
        return
    if not any(o.get("PartName") == "/word/styles.xml"
               for o in ct.findall("{http://schemas.openxmlformats.org/package/2006/content-types}Override")):
        o = etree.SubElement(
            ct, "{http://schemas.openxmlformats.org/package/2006/content-types}Override")
        o.set("PartName", "/word/styles.xml")
        o.set("ContentType",
              "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")
    pkg.mark_dirty(ct_part)

    rels_part = "word/_rels/document.xml.rels"
    try:
        rels = pkg.xml(rels_part)
    except KeyError:
        return
    RNS = "http://schemas.openxmlformats.org/package/2006/relationships"
    if not any(r.get("Type", "").endswith("/styles") for r in rels.findall("{%s}Relationship" % RNS)):
        ids = [r.get("Id") for r in rels.findall("{%s}Relationship" % RNS)]
        n = 1
        while ("rId%d" % n) in ids:
            n += 1
        r = etree.SubElement(rels, "{%s}Relationship" % RNS)
        r.set("Id", "rId%d" % n)
        r.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles")
        r.set("Target", "styles.xml")
    pkg.mark_dirty(rels_part)


def _has_style(root, style_id: str) -> bool:
    for s in root.findall(q("style")):
        if s.get(q("styleId")) == style_id:
            return True
    return False


def _upsert_style(root, style_id: str, name: str, d: dict, outline_level=None,
                  tabs=None):
    """写入（或覆盖）一个段落样式定义。

    `tabs`：要附加的 `w:tabs` 元素列表（目前只有目录条目用得到 —— 见
    `copy_toc_tab_stops`）。
    """
    for s in list(root.findall(q("style"))):
        if s.get(q("styleId")) == style_id:
            root.remove(s)
    st = etree.SubElement(root, q("style"))
    st.set(q("type"), "paragraph")
    st.set(q("styleId"), style_id)
    st.append(_mk("name", val=name))
    normal = None
    for s in root.findall(q("style")):
        if s.get(q("styleId")) == "Normal":
            normal = s
            break
    if normal is not None and style_id != "Normal":
        st.append(_mk("basedOn", val="Normal"))
    st.append(_mk("qFormat"))
    ppr = _build_ppr(d, outline_level=outline_level)
    if tabs:
        # 注意：`w:tab` 只能作为 `w:tabs` 的子元素存在，直接挂到 pPr 上
        # Word 会忽略（实测就是这样：XML 里有 w:tab，但引导点依旧不出现）。
        tabs_el = etree.Element(q("tabs"))
        for t in tabs:
            tabs_el.append(copy.deepcopy(t))
        ppr.append(tabs_el)
        _order_ppr(ppr)          # tabs 必须排在 spacing 之前
    st.append(ppr)
    st.append(_build_rpr(d))
    return st


def copy_toc_tab_stops(root):
    """从文档原有的目录样式里抄出"带引导点的制表位"，给 `RF_目录条目` 用。

    为什么必须补这一步
    ------------------
    目录条目段落原来挂的是 `toc 1/2/3` 样式（这些样式的 pPr 里带
    `<w:tab w:val="right" w:leader="dot" w:pos="8296"/>`，标题与页码之间的
    「…………」就是它画出来的）。套用规范后这些段落改挂 `RF_目录条目`，而
    `_set_para_style` 会**清掉段落自己的直接格式（含制表位）**，于是：

        RF_目录条目 没有 tabs  +  段落的 tabs 被清掉  =  引导点消失、页码不右对齐

    即使用户在 Word 里刷新目录域，条目会被 `toc N` 重新生成（那部分我们在
    `sync_toc_styles` 里保住了 tabs），但只要不刷新（apply 默认
    `--no-refresh-fields`），看到的就是没有引导点的版本。所以这里把制表位
    直接写进 `RF_目录条目` 样式，两条路径都能对。

    返回：可直接 append 到 pPr 的 `w:tab` 元素列表；找不到就返回 []（不猜位置）。
    """
    cand = []
    for s in root.findall(q("style")):
        if s.get(q("type")) not in (None, "paragraph"):
            continue
        nm = s.find(q("name"))
        name = (nm.get(q("val")) if nm is not None else "") or ""
        sid = s.get(q("styleId")) or ""
        low = name.lower()
        is_title = low in ("toc heading", "toc 标题") or name in ("目录标题", "目  录")
        if is_title:
            continue
        if not (low.startswith("toc") or "手动目录" in name or "目录" in name):
            continue
        ppr = s.find(q("pPr"))
        if ppr is None:
            continue
        tabs = ppr.find(q("tabs"))
        if tabs is None:
            continue
        for tb in tabs.findall(q("tab")):
            if (tb.get(q("leader")) or "").strip():
                cand.append(tb)
        if cand:
            break
    if not cand:
        return []
    # 归一：只保留"右对齐 + 有点前导符"的制表位（真正画引导点的那一个），
    # 以及靠左的常规位；避免把源文档里乱七八糟的制表位一并搬过来。
    out, seen = [], set()
    for tb in cand:
        val = (tb.get(q("val")) or "left").strip()
        leader = (tb.get(q("leader")) or "").strip()
        pos = (tb.get(q("pos")) or "").strip()
        if val == "right" and leader and leader != "none":
            key = ("right", leader, pos)
        elif val == "left" and not leader:
            key = ("left", "", pos)
        else:
            continue
        if key in seen:
            continue
        seen.add(key)
        out.append(copy.deepcopy(tb))
    return out


# ---------------------------------------------------------------- 段落改写

def _strip_run_props(rpr):
    if rpr is None:
        return
    for ch in list(rpr):
        if ch.tag in STRIP_RUN_TAGS:
            rpr.remove(ch)
    parent = rpr.getparent()
    if parent is not None and len(rpr) == 0:
        parent.remove(rpr)


def _order_ppr(ppr):
    """按 schema 顺序重排 pPr 子元素（保 numPr/sectPr 位置正确）。"""
    have: dict = {}
    extra = []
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


def _set_para_style(p, style_id: str, strip: bool = True,
                    spec_dict: Optional[dict] = None) -> bool:
    """
    给段落套上 style_id，并按需清掉冲突的直接格式。

    `spec_dict`：该角色在规范里的格式。**只在段落仍带 `w:numPr` 时用到** ——
    OOXML 的格式优先级是 `直接段落格式 > 编号级别 > 段落样式 > docDefaults`，
    所以挂着自动编号的段落（列表项）会拿到**编号级别的缩进**（通常是悬挂缩进、
    首行缩进 0），把我们套的样式盖掉 —— 实测表现为"7.2 建议里的 1、2、3、
    以及 `2、第四纪地层` 后面的正文都没有首行缩进"。
    把这些格式**作为直接格式**写上，优先级就反过来了。
    """
    ppr = p.find(q("pPr"))
    new = etree.Element(q("pPr"))
    new.append(_mk("pStyle", val=style_id))
    has_num = False
    if ppr is not None:
        for ch in list(ppr):
            if ch.tag in KEEP_PPR_TAGS:
                new.append(ch)          # 保住分节符与自动编号
                if ch.tag == q("numPr"):
                    has_num = True
        idx = list(p).index(ppr)
        p.remove(ppr)
        p.insert(idx, new)
        if strip:
            old_rpr = ppr.find(q("rPr"))
            if old_rpr is not None:
                _strip_run_props(old_rpr)
    else:
        p.insert(0, new)
    if strip:
        for r in p.iter(q("r")):
            _strip_run_props(r.find(q("rPr")))
    if has_num and spec_dict:
        d = dict(spec_dict)
        d.pop("outline_level", None)
        for ch in _build_ppr(d):
            if ch.tag not in (q("pStyle"), q("numPr"), q("sectPr")):
                new.append(ch)
        _order_ppr(new)
    return True


# ------------------------------------------------- 角色内"强调"的逐段还原

# rPr 子元素的 schema 顺序（用于把 b / i 插到正确位置 —— 顺序错了 Word 会拒绝）
_RPR_ORDER = (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath",
)


def _set_onoff(rpr, tag: str, value: bool) -> None:
    """在 rPr 上写 `w:b` / `w:i`（按 schema 顺序插到正确位置）。"""
    for old in rpr.findall(q(tag)):
        rpr.remove(old)
    el = etree.Element(q(tag))
    if not value:
        el.set(q("val"), "0")
    after = _RPR_ORDER[_RPR_ORDER.index(tag) + 1:]
    idx = len(rpr)
    for i, ch in enumerate(rpr):
        if ch.tag.split("}")[-1] in after:
            idx = i
            break
    rpr.insert(idx, el)


def apply_emphasis_by_text(all_paras: list, role_specs: dict,
                           scope_from: int = 0) -> dict:
    """
    把"角色内不一致的强调格式"（加粗/斜体）按**段落文本**逐段还原成格式源的真实值。

    背景（实测）
    ------------
    加粗常常是**语义**而不是版式：同一角色里，小标题式的列表项加粗、
    普通枚举项不加粗。实测勘查设计报告的「列表项」加粗只占 0.636（22 段里 14 段），
    众数取"加粗"后另外 7 段被错误加粗 —— 其中「（1）松散岩类孔隙潜水：」与紧邻的
    「（2）基岩裂隙水：」一条加粗一条不加粗，**同一条列表里两种字形**。

    做法：规范提取阶段已把"少数派"按归一化文本记进 `roles[角色]["by_text"]`；
    这里逐段查表，命中就以**直接格式**写上（直接格式优先级高于段落样式，必定生效）。
    版式类维度（字号/行距/缩进/对齐）不在此列，仍按众数统一 —— 那才是"规范"。
    """
    stats: dict = {}
    for it in all_paras:
        if it.index < scope_from:
            continue
        # 题注是统一格式：不还原“个别题注加粗/不加粗”的 by_text 例外，
        # 否则同一种题注会出现有的加粗、有的不加粗（例如“表2.4-2 …单位：万亩”）。
        if it.role in getattr(R, "CAPTION_ROLES", ()):
            continue
        d = role_specs.get(it.role)
        if not d:
            continue
        bt = d.get("by_text")
        if not bt:
            continue
        key = R.norm_key(it.text)
        if not key:
            continue
        for dim in ("bold", "italic"):
            mapping = bt.get(dim)
            if not mapping or key not in mapping:
                continue
            tag = "b" if dim == "bold" else "i"
            val = bool(mapping[key])
            for r in it.elem.iter(q("r")):
                rpr = r.find(q("rPr"))
                if rpr is None:
                    rpr = etree.Element(q("rPr"))
                    r.insert(0, rpr)
                _set_onoff(rpr, tag, val)
            # 段落标记（¶）的 rPr 也要写：不然 Word/WPS 把整段读成"混合加粗"
            # （实测：COM 的 Range.Font.Bold 返回 wdUndefined，看着像加粗）。
            # rPr 在 pPr 里必须排在 sectPr / pPrChange 之前。
            ppr = it.elem.find(q("pPr"))
            if ppr is not None:
                prpr = ppr.find(q("rPr"))
                if prpr is None:
                    prpr = etree.Element(q("rPr"))
                    idx = len(ppr)
                    for i, ch in enumerate(ppr):
                        if ch.tag in (q("sectPr"), q("pPrChange")):
                            idx = i
                            break
                    ppr.insert(idx, prpr)
                _set_onoff(prpr, tag, val)
            stats[dim] = stats.get(dim, 0) + 1
    return stats


# ---------------------------------------------------------------- 章节分节

def _governing_sectpr(para, body):
    """
    找出"管辖某个段落的页面设置"——即它**之后**遇到的第一个 sectPr。

    OOXML 里 sectPr 分两种：段落级（在 `w:pPr` 里，结束一个节）和 body 级
    （最后一个节）。一个段落属于"它之后第一个 sectPr"所定义的那个节。

    为什么不能统一复制文档末尾那份（实测隐患）：勘查设计这类报告常见
    **封面 A4 + 正文 A3** 的多套页面设置，如果一律复制最后一份，
    前面各节的纸张大小会被改掉。
    """
    for sib in para.itersiblings():
        if sib.tag == q("p"):
            ppr = sib.find(q("pPr"))
            if ppr is not None:
                sp = ppr.find(q("sectPr"))
                if sp is not None:
                    return sp
    return body.find(q("sectPr"))


# 段落之间的"中性标记"：书签、批注范围、校对错误标记等。
# 实测踩坑：`w:p.getprevious()` 返回的**不是上一个段落**，而可能是 `w:bookmarkEnd`
# （Word 会在很多位置插书签）—— 早期回看逻辑一遇到非段落就停，
# 导致"两个分节符连用造成空白页"始终检测不到、也修不掉。
_NEUTRAL_SIBLINGS = (q("bookmarkStart"), q("bookmarkEnd"), q("proofErr"),
                     q("commentRangeStart"), q("commentRangeEnd"),
                     q("permStart"), q("permEnd"))


def prev_block(el):
    """往前找一个"有意义的块"（段落或表格），跳过书签等中性标记。"""
    probe = el.getprevious()
    while probe is not None and probe.tag in _NEUTRAL_SIBLINGS:
        probe = probe.getprevious()
    return probe


def _has_sectpr(p) -> bool:
    if p is None or p.tag != q("p"):
        return False
    ppr = p.find(q("pPr"))
    return ppr is not None and ppr.find(q("sectPr")) is not None


# sectPr 里"决定版面"的子元素 —— 合并两个节之前必须比对它们
_SECT_LAYOUT_TAGS = ("cols", "pgSz", "pgMar", "titlePg", "paperSrc",
                     "headerReference", "footerReference", "docGrid")


def _sect_signature(sp):
    """把 sectPr 的版面相关部分做成可比较的签名（分栏、纸张、页边距、页眉页脚）。"""
    parts = []
    for tag in _SECT_LAYOUT_TAGS:
        for el in sp.findall(q(tag)):
            attrs = tuple(sorted((k.split("}")[-1], v) for k, v in el.attrib.items()))
            parts.append((tag, attrs, el.text))
    return tuple(parts)


def _next_sectpr(p, body):
    """p 之后第一个 sectPr（去掉 p 上的分节符后，合并进来的内容就归它管）。"""
    for sib in p.itersiblings():
        if sib.tag == q("p"):
            ppr = sib.find(q("pPr"))
            if ppr is not None:
                sp = ppr.find(q("sectPr"))
                if sp is not None:
                    return sp
    return body.find(q("sectPr"))


def _sectpr_before(p, body):
    """
    在 p 之前（跳过紧邻的空段落）找分节符。
    找到返回 True —— 说明这一处**已经是新的一节开始**，不该再加分节符。
    """
    probe = prev_block(p)
    while probe is not None and probe.tag == q("p"):
        if _has_sectpr(probe):
            return True
        if para_text(probe).strip():
            return False            # 遇到有内容的段落：它属于上一节，不算"已在节首"
        probe = prev_block(probe)
    return False


def _pbb_effective(el) -> bool:
    """`w:pageBreakBefore` 是否**真的生效**。

    极易踩坑：`<w:pageBreakBefore w:val="0"/>` 的语义是"**显式关闭**段前分页"，
    通常用来压掉某个样式里的段前分页 —— **只看元素在不在会误判**。
    实测勘查设计报告封面签署栏 8 段全是 `val="0"`（真实生效的分页是 0 处），
    而校验脚本把它们当成 8 处"待清理的分页"，得出完全错误的结论。
    """
    v = el.get(q("val"))
    return v is None or str(v).lower() not in ("0", "false", "off")


def _strip_page_breaks(p) -> int:
    """
    清掉段落里的**手动分页**设置。两种机制都要处理：

    * `w:br w:type="page"`      —— 行内分页符（永远生效，直接删元素）
    * `w:pPr/w:pageBreakBefore` —— 段落属性"段前分页"

    为什么：它们与后面的"下一页分节符"会**叠加**成两张纸 ——
    第一张是分页造成的空页，第二张才是新节。
    实测：勘查设计报告第五/六/七章的**标题段落自己带 `w:br type="page"`**，
    而它们前面刚插了分节符 → 每章多一张白页（30 页 vs 27 页）。

    `pageBreakBefore` 的处理原则：**不删元素，只改写成 `w:val="0"`**。
    因为该元素常常是"压掉样式里段前分页"的守卫，删掉它反而会让样式的
    段前分页复活、凭空多出分页；写成 0 既保证不生效，又保留守卫语义。
    """
    n = 0
    ppr = p.find(q("pPr"))
    if ppr is not None:
        for el in ppr.findall(q("pageBreakBefore")):
            if not _pbb_effective(el):
                continue                      # 本来就是 val=0：别碰
            el.set(q("val"), "0")
            n += 1
    for r in list(p.iter(q("r"))):
        for br in list(r.findall(q("br"))):
            if (br.get(q("type")) or "").lower() == "page":
                r.remove(br)
                n += 1
        if not any(x.tag != q("rPr") for x in r):     # run 只剩 rPr 了，一并删掉
            parent = r.getparent()
            if parent is not None:
                parent.remove(r)
    return n


def strip_page_breaks_near_sections(all_paras: list, scope_from: int = 0) -> int:
    """
    清掉"与下一页分节符连用"的手动分页设置。

    规则（用户要求）：**分节符（下一页）与分页符连用时，只保留分节符。**
    两种分页机制都要清：
      * `w:pPr/w:pageBreakBefore`（段前分页）
      * `w:br w:type="page"`（行内分页符）
    范围：带 sectPr 的段落自身 + 它前面连续的**空段落** + 夹在中间的那个
    有内容的段落（分页符常常挂在它上面）。
    """
    removed = 0
    for it in all_paras:
        if it.index < scope_from:
            continue
        p = it.elem
        if not _has_sectpr(p):
            continue
        removed += _strip_page_breaks(p)
        probe = prev_block(p)
        while probe is not None and probe.tag == q("p"):
            removed += _strip_page_breaks(probe)
            if para_text(probe).strip():
                break
            probe = prev_block(probe)
        # **分节符之后的第一段也要清**（实测漏网的就是这种）：
        # 章节标题段落自己带 `w:br type="page"`，前面又插了分节符（下一页），
        # 两者叠加 → 标题前面多一张白纸。之前只往"前"找，完全没覆盖。
        nxt = p.getnext()
        while nxt is not None and nxt.tag in _NEUTRAL_SIBLINGS:
            nxt = nxt.getnext()
        if nxt is not None and nxt.tag == q("p"):
            removed += _strip_page_breaks(nxt)
    return removed


def count_page_breaks_near_sections(all_paras: list, scope_from: int = 0) -> list:
    """自检：还有哪些"分节符旁边仍有分页设置"的位置（应为空列表）。"""
    left = []
    for it in all_paras:
        if it.index < scope_from:
            continue
        p = it.elem
        if not _has_sectpr(p):
            continue
        targets = [p]
        probe = prev_block(p)
        while probe is not None and probe.tag == q("p"):
            targets.append(probe)
            if para_text(probe).strip():
                break
            probe = prev_block(probe)
        nxt = p.getnext()
        while nxt is not None and nxt.tag in _NEUTRAL_SIBLINGS:
            nxt = nxt.getnext()
        if nxt is not None and nxt.tag == q("p"):
            targets.append(nxt)
        for t in targets:
            ppr = t.find(q("pPr"))
            if ppr is not None:
                for el in ppr.findall(q("pageBreakBefore")):
                    if _pbb_effective(el):        # val=0 是"显式关闭"，不算残留
                        left.append((it.index, "pageBreakBefore", para_text(t).strip()[:20]))
            for br in t.iter(q("br")):
                if (br.get(q("type")) or "").lower() == "page":
                    left.append((it.index, "w:br page", para_text(t).strip()[:20]))
    return left


def dedupe_section_breaks(all_paras: list, scope_from: int = 0) -> int:
    """
    去掉"连用"的分节符 —— 它们是**空白页**的成因。

    两个分节符之间只有空段落时，中间那一段就是一个空节，渲染出来是一张白页。
    做法：段落带 sectPr，且往前跳过空段落就能碰到另一个带 sectPr 的段落 → 去掉当前这个。
    """
    removed = 0
    for it in all_paras:
        if it.index < scope_from:
            continue
        p = it.elem
        if not _has_sectpr(p):
            continue
        body = p.getparent()          # 带分节符的段落是 body 的直接子元素
        probe = prev_block(p)
        while probe is not None and probe.tag == q("p"):
            if _has_sectpr(probe):
                ppr = p.find(q("pPr"))
                if para_text(p).strip():
                    # 当前段落有内容（典型是"第一篇"要独占一页）：
                    # 删**前面那个**分节符，它的内容并入本段所在的节。
                    victim, keep_el = probe.find(q("pPr")), ppr
                    # 这时并入的是**有内容**的段落，两个节的版面必须一致，
                    # 否则会把"双栏"并成"单栏"（实测踩过的坑）。
                    a_el = victim.find(q("sectPr"))
                    b_el = None if keep_el is None else keep_el.find(q("sectPr"))
                    if b_el is None or _sect_signature(a_el) != _sect_signature(b_el):
                        break
                else:
                    # 当前段落是空段落：这一节里**只有空段落**（循环只跳过空段落），
                    # 把它并进后面那个节不会影响任何正文的分栏，**无条件安全**。
                    victim = ppr
                for old in victim.findall(q("sectPr")):
                    victim.remove(old)
                    removed += 1
                break
            if para_text(probe).strip():
                break
            probe = prev_block(probe)
    return removed


def insert_chapter_section_breaks(pkg: DocxPackage, all_paras: list,
                                  scope_from: int = 0) -> dict:
    """
    每个大章节（一级标题）前插入**分节符（下一页）**，让每章从新的一页开始。

    OOXML 里"分节符"不是独立元素，而是**藏在上一段段落的 `w:pPr/w:sectPr`** 里：
    该段落结束一个节，它携带的 sectPr 就是这个节的页面设置。
    所以做法是：把**管辖该章节的那份 sectPr** 复制一份、`w:type` 设为 `nextPage`，
    挂到"章节标题的前一个段落"上。

    注意 `w:type` 在 sectPr 里必须排在 headerReference/footerReference **之后**，
    直接 insert(0) 会产出 schema 非法的文档。
    """
    body = pkg.body
    if body.find(q("sectPr")) is None:
        return {"inserted": 0, "skipped": 0,
                "error": "文档没有 body 级 sectPr，跳过章节分节"}
    heads = [it for it in all_paras
             if it.index >= scope_from and not it.in_table
             and it.role in (R.ROLE_HEADING1, R.ROLE_ATTACH,
                             R.ROLE_APPENDIX)]
    inserted = skipped = 0
    for h in heads:                        # **包括第一个**：第一篇也要单独起页
        p = h.elem
        is_part = R.is_part_heading(h.text)
        # 篇标题（第X篇/第X部分）要求**独占一页**：给它自己补一个分节符，
        # 后面的章就必然另起一页。**但前面不再另加** —— 实测坑：篇标题前面
        # 往往已经有分节符，再加一个、中间又全是空段落，就会多出一张白页。
        if is_part and not _has_sectpr(p):
            ppr = p.find(q("pPr"))
            if ppr is None:
                ppr = etree.Element(q("pPr"))
                p.insert(0, ppr)
            tpl = _governing_sectpr(p, body) or body.find(q("sectPr"))
            if tpl is not None:
                ppr.append(_sect_next_page(tpl))
        # 该章前已经有分节符（可能隔着几个空段落）→ 它本来就从新节开始，
        # 再加一个会变成"两个分节符连用" → 空白页。
        if _sectpr_before(p, body):
            skipped += 1
            continue
        template = _governing_sectpr(p, body)   # 该章所在节的页面设置
        if template is None:
            continue
        # 前面若还有手动分页符，会和分节符叠成空白页 —— 先清掉
        probe = prev_block(p)
        while probe is not None and probe.tag == q("p"):
            _strip_page_breaks(probe)
            if para_text(probe).strip():
                break
            probe = prev_block(probe)
        prev = prev_block(p)
        if prev is not None and prev.tag == q("p"):
            ppr = prev.find(q("pPr"))
            if ppr is None:
                ppr = etree.Element(q("pPr"))
                prev.insert(0, ppr)
            ppr.append(_sect_next_page(template))
            inserted += 1
            continue
        # 前面不是段落（表格/其它块）—— 新建一个空段落承载分节符
        np = etree.Element(q("p"))
        ppr = etree.SubElement(np, q("pPr"))
        ppr.append(_sect_next_page(template))
        p.addprevious(np)
        inserted += 1
    if inserted:
        pkg.mark_dirty("word/document.xml")
    return {"inserted": inserted, "skipped": skipped}


def reset_page_numbering(pkg: DocxPackage) -> int:
    """
    去掉各节**手工指定的起始页码**（`w:pgNumType/@w:start`），让页码连续编号。

    为什么必须做（实测）：这份报告每个节都写了 `start=0/1/6/13…`，这些值是按
    **原来的分节边界**算好的。一旦我们拆分/合并了节，这些值就全部失效 ——
    表现为页码重复（目录里所有条目都显示 1）。
    分节边界变了，页码只能交给 Word 按实际版面重新连续编号。
    """
    body = pkg.body
    n = 0
    for sp in list(body.iter(q("sectPr"))):
        for old in sp.findall(q("pgNumType")):
            sp.remove(old)
            n += 1
    if n:
        pkg.mark_dirty("word/document.xml")
    return n


def restart_page_numbering_at_body(pkg: DocxPackage, all_paras: list,
                                   toc_end: int = -1) -> dict:
    """
    让**正文（第一章）所在的那一节从 1 开始编码**。

    用户口径：页码应该从第一章的第一页开始编码（封面、目录不占用正文页码）。

    做法：在"目录结束之后第一个一级标题（找不到就用第一个非空段落）"所属的分节上
    写 `w:pgNumType w:start="1"`。分节符本身由 `chapter_section_breaks` 插入，
    所以第一章通常正好是一节的开始，写在这节上就等于"正文从 1 起算"。

    注意与 `reset_page_numbering` 的分工：那个负责**清掉**按旧分节算好的
    起始页码（否则页码会重复），这里负责在正确的节上**重新设一个 1**。
    """
    body = pkg.body
    if body is None:
        return {"ok": False, "reason": "文档没有 body"}

    start = toc_end + 1 if toc_end >= 0 else 0

    # 目录区里还有"图目录 / 表目录"这类**独立的小目录**，它们的标题在角色判定上
    # 会被算成一级标题（实测：锚点因此落到了「表目录」上，页码就从图/表目录开始算了）。
    # 所以这里要把"目录系"的段落整体跳过，锚点才是真正的正文第一章。
    _TOC_LABELS = {"目录", "目次", "contents", "图目录", "表目录", "附表目录", "附图目录"}

    def _is_tocish(it) -> bool:
        nm = (it.style_name or "").lower()
        if nm.startswith("toc") or "手动目录" in (it.style_name or ""):
            return True
        t = (it.text or "").strip().replace(" ", "").replace("\u3000", "")
        return t in _TOC_LABELS

    target = None
    for it in all_paras:                       # 优先：第一章（一级标题）
        if it.index < start or _is_tocish(it):
            continue
        if it.role == R.ROLE_HEADING1 and (it.text or "").strip():
            target = it.elem
            break
    if target is None:                         # 兜底：目录之后第一个非空段落
        for it in all_paras:
            if it.index < start or _is_tocish(it):
                continue
            if (it.text or "").strip():
                target = it.elem
                break
    if target is None:
        return {"ok": False, "reason": "未找到正文起始段落"}

    sp = _governing_sectpr(target, body)
    if sp is None:
        return {"ok": False, "reason": "未找到正文起始段落所属的节"}

    for old in sp.findall(q("pgNumType")):
        sp.remove(old)
    el = _mk("pgNumType")
    el.set(q("start"), "1")
    # CT_SectPr 子元素顺序：pgNumType 必须排在 cols 之前
    idx = len(sp)
    for i, ch in enumerate(sp):
        if ch.tag in (q("cols"), q("formProt"), q("vAlign"), q("noEndnote"),
                      q("titlePg"), q("textDirection"), q("bidi"),
                      q("rtlGutter"), q("docGrid"), q("printerSettings")):
            idx = i
            break
    sp.insert(idx, el)
    pkg.mark_dirty("word/document.xml")

    at = "".join(t.text or "" for t in target.iter(q("t"))).strip()
    return {"ok": True, "at": at[:36]}


def _sect_next_page(tail):
    """
    复制一份文档级 sectPr，把分节类型设为"下一页"。

    同时**去掉手工指定的起始页码**（`w:pgNumType`）——
    实测踩坑：这份报告的每个节都写了 `pgNumType start=0/1/6/13…`，这些值是按
    **原来的分节边界**算好的。把一节拆成两节后，新节沿用同一个起始值会**页码重复
    计数**，目录里的页码全变成 1。去掉它 = 新节接着上一节连续编号（Word 默认行为）。
    """
    sp = copy.deepcopy(tail)
    for t in sp.findall(q("type")):
        sp.remove(t)
    for old in sp.findall(q("pgNumType")):
        sp.remove(old)
    idx = 0
    for i, ch in enumerate(sp):            # type 要排在页眉页脚引用之后
        if ch.tag in (q("headerReference"), q("footerReference")):
            idx = i + 1
    sp.insert(idx, _mk("type", val="nextPage"))
    return sp


# ---------------------------------------------------------------- 样式清理

# 这些样式即使"看起来没人用"也要保留：它们是各类型的默认样式，
# Word/WPS 内部依赖它们存在。
_ALWAYS_KEEP = {"Normal", "DefaultParagraphFont", "TableNormal", "NoList",
                "NormalTable", "DefaultTableStyle"}


def prune_unused_styles(pkg: DocxPackage) -> dict:
    """
    删除 styles.xml 里**没有任何引用**的样式。

    引用来源要全部扫到，漏一个就会删掉正在用的样式、把文档改坏：
      * 各 XML 部件里的 `w:pStyle` / `w:rStyle` / `w:tblStyle`（含页眉页脚、
        脚注尾注、批注 —— 只扫 document.xml 是不够的）；
      * numbering.xml 里各级的 `w:pStyle`；
      * 样式之间的 `w:basedOn` / `w:link` / `w:next` 链（传递闭包）；
      * 带 `w:default="1"` 的默认样式。
    """
    root = pkg.styles_root
    if root is None:
        return {"removed": 0, "kept": 0}
    # **先把内存改动落盘到 parts**：否则下面按字节扫描时看到的是磁盘旧内容，
    # 会把刚生成、段落正在引用的样式误判成"无用样式"删掉。
    pkg.flush()
    used = set(_ALWAYS_KEEP)
    for s in root.findall(q("style")):
        sid = s.get(q("styleId"))
        if s.get(q("default")) in ("1", "true") and sid:
            used.add(sid)
        for tag in ("basedOn", "link", "next"):
            el = s.find(q(tag))
            if el is not None and el.get(q("val")):
                used.add(el.get(q("val")))

    pat = re.compile(rb'w:(?:pStyle|rStyle|tblStyle)\s+w:val="([^"]+)"')
    for name in list(pkg.parts.keys()):
        if not name.startswith("word/") or not name.endswith(".xml"):
            continue
        if name in ("word/styles.xml",):
            continue
        try:
            for m in pat.finditer(pkg.parts[name]):
                used.add(m.group(1).decode("utf-8", "ignore"))
        except Exception:
            pass

    by_id = {}
    for s in root.findall(q("style")):
        by_id[s.get(q("styleId"))] = s
    changed = True
    while changed:                          # basedOn 链的传递闭包
        changed = False
        for sid in list(used):
            s = by_id.get(sid)
            if s is None:
                continue
            for tag in ("basedOn", "link", "next"):
                el = s.find(q(tag))
                if el is not None and el.get(q("val")) not in used:
                    used.add(el.get(q("val")))
                    changed = True

    removed = []
    for s in list(root.findall(q("style"))):
        sid = s.get(q("styleId"))
        if sid not in used:
            root.remove(s)
            removed.append(sid)
    if removed:
        pkg.mark_dirty("word/styles.xml")
    # 兜底自检：确认没有把"仍被引用"的样式删掉（宁可少删，不可删错）
    pkg.flush()
    missing = set()
    for name in list(pkg.parts.keys()):
        if not name.startswith("word/") or not name.endswith(".xml") or name == "word/styles.xml":
            continue
        for m in pat.finditer(pkg.parts[name]):
            sid = m.group(1).decode("utf-8", "ignore")
            if sid and sid not in used:
                missing.add(sid)
    return {"removed": len(removed), "kept": len(used), "samples": removed[:12],
            "still_referenced": sorted(missing)[:12]}


# ---------------------------------------------------------------- 主入口

# 重写样式定义时必须原样保留的 pPr 子元素：
# 规范（spec）只管字体/字号/行距/缩进/对齐，管不到"制表位"。而目录的
# "标题…………页码"引导点**全部**来自 pPr 里的
#     <w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8296"/></w:tabs>
# 早先 _restyle_style 把整个 pPr 换成按规范重建的 pPr（只有 spacing/ind/jc），
# tabs 一并丢掉 —— 实测表现为"目录里标题与页码之间的……消失、页码也不再右对齐"。
_RESTYLE_KEEP_PPR_TAGS = (q("tabs"),)


def _restyle_style(style_el, d: dict):
    """把某个样式定义的段落/字符格式整体替换成 d（保留 w:tabs 等结构性子元素）。"""
    kept = []
    old_ppr = style_el.find(q("pPr"))
    if old_ppr is not None:
        for ch in old_ppr:
            if ch.tag in _RESTYLE_KEEP_PPR_TAGS:
                kept.append(copy.deepcopy(ch))
    for tag in ("pPr", "rPr"):
        for old in style_el.findall(q(tag)):
            style_el.remove(old)
    new_ppr = _build_ppr(d)
    for ch in kept:
        new_ppr.append(ch)
    if not kept and d.get("tabs"):
        tabs_el = etree.Element(q("tabs"))
        for tb in _tabs_from_spec(d.get("tabs")):
            tabs_el.append(tb)
        if len(tabs_el):
            new_ppr.append(tabs_el)
    _order_ppr(new_ppr)          # tabs 必须排在 spacing 之前
    style_el.append(new_ppr)
    style_el.append(_build_rpr(d))


def _toc_level(name: str, sid: str) -> int:
    """从目录样式名里取出级别：'toc 2' -> 2，'WPSOffice手动目录 3' -> 3。"""
    import re as _re
    for src in (name or "", sid or ""):
        m = _re.search(r"(\d+)\s*$", src.strip())
        if m:
            return max(1, int(m.group(1)))
    return 1


def drop_stale_toc_lines(pkg: DocxPackage) -> dict:
    """
    删掉"目录标题"与"TOC 域"之间残留的**手动目录条目**。

    为什么必须删（实测）
    --------------------
    未排版的素材稿里常常还留着 Word/WPS 上一版**手工目录**的残行。它们
    **不在 TOC 域的范围里**，所以刷新目录时不会被覆盖，会在目录开头留下
    孤零零一行 —— 实测勘查设计报告：

        目  录
        勘查部分          ← 残留的手动目录条目（多出来的一行）
        第一篇 勘查部分5   ← TOC 域生成的真正条目
        第一章 前言6
        ...

    这行还拿不到目录样式，格式与下面的条目不一致，看起来就是"目录格式很奇怪"。
    判断范围只取 **目录标题之后、TOC 域之前** 这一段：这里本来就不该有正文
    （目录就是那个域），所以是安全的。
    """
    body = pkg.body
    if body is None:
        return {"removed": 0}
    blocks = list(R.iter_block_elements(body))
    title_i = field_i = None
    for i, b in enumerate(blocks):
        if b.tag != q("p"):
            continue
        txt = para_text(b).replace(" ", "").replace("\u3000", "").strip()
        if title_i is None and txt in ("目录", "目次"):
            title_i = i
        if field_i is None and any("TOC" in (e.text or "")
                                   for e in b.iter(q("instrText"))):
            field_i = i
    if title_i is None or field_i is None or field_i <= title_i + 1:
        return {"removed": 0, "texts": []}
    removed, texts = 0, []
    for i in range(title_i + 1, field_i):
        b = blocks[i]
        if b.tag != q("p"):
            continue
        txt = para_text(b).strip()
        if not txt:
            continue                      # 空段落留着，不影响外观
        if txt[-1:] in "。；;！？":
            continue                      # 像完整句子的不动，避免误删正文
        texts.append(txt[:24])
        b.getparent().remove(b)
        removed += 1
    if removed:
        pkg.mark_dirty("word/document.xml")
    return {"removed": removed, "texts": texts}


def sync_toc_styles(root, spec: dict, indent_chars: float = 2.0) -> list:
    """
    把 Word/WPS **自己用的目录样式**改成规范里的目录格式。

    为什么必须做这一步（实测）：目标文档的目录条目用的是
    `WPSOffice手动目录 1/2/3`（字号 20 半磅 = 五号、宋体），另有一组
    `toc 1..9`。刷新目录时 **WPS 会按这些样式重新生成条目**，
    所以我们给段落套的 `RF_目录条目` 会被整个覆盖掉 ——
    只改段落是没用的，必须改样式定义本身。

    缩进口径（用户要求）：**取消首行缩进，但保留"文本之前"（左缩进）**，
    并按级别递进 —— 1 级 0 字符、2 级 2 字符、3 级 4 字符……
    indent_chars 是每级的递增量。
    """
    entry = (spec.get("roles") or {}).get(R.ROLE_TOC_ENTRY)
    title = (spec.get("roles") or {}).get(R.ROLE_TOC_TITLE)
    levels = ((spec.get("parts") or {}).get("toc") or {}).get("levels") or {}
    changed = []
    for s in root.findall(q("style")):
        if s.get(q("type")) not in (None, "paragraph"):
            continue
        sid = s.get(q("styleId")) or ""
        if sid.startswith("RF"):
            continue                       # 我们自己生成的，已经是规范值
        nm = s.find(q("name"))
        name = (nm.get(q("val")) if nm is not None else "") or ""
        low = name.lower()
        is_title = low in ("toc heading", "toc 标题") or name in ("目录标题", "目  录")
        is_entry = (low.startswith("toc") or "手动目录" in name) and not is_title
        if is_title and title:
            _restyle_style(s, title)
            changed.append(name or sid)
        elif is_entry and entry:
            lvl = _toc_level(name, sid)
            if str(lvl) in levels:
                d = dict(levels[str(lvl)])
            else:
                d = dict(entry)
                d["left_indent_chars"] = max(0.0, (lvl - 1) * float(indent_chars))
            d["first_line_indent_chars"] = 0.0
            d["first_line_indent_pt"] = None
            d["hanging_indent_chars"] = 0.0
            _restyle_style(s, d)
            changed.append("%s(L%d)" % (name or sid, lvl))
    return changed


def apply_spec(spec: dict, target_path: str, out_path: str,
               prefix: str = "RF", only_roles: Optional[list] = None,
               strip: bool = True, scope: str = "from-toc",
               number_headings: bool = False, number_captions: bool = False,
               update_fields: bool = False, toc_style: str = "body-like",
               normalize_images: bool = True,
               chapter_section_breaks: bool = True,
               prune_styles: bool = True,
               fix_units: bool = True,
               copy_list_numbering: bool = True,
               align_emphasis: bool = True,
               toc_indent_chars: float = 2.0,
               drop_stale_toc: bool = True,
               clean_pre_toc: bool = False,
               page_number_from_body: bool = False,
               cover_mode: str = "preserve",
               capture_cover_styles: bool = True,
               apply_page_setup: bool = True,
               apply_header_footer: bool = True,
               apply_table_format: bool = True,
               table_style: str = "template",
               header_odd_text: Optional[str] = None,
               header_even_text: Optional[str] = None,
               caption_chapter: str = "auto") -> dict:
    """
    按 spec 对 target_path 排版，结果写入 out_path。

    prefix          生成的样式 ID/名称前缀（默认 RF）
    scope           "from-toc"=目录及其之后都调整，目录以前（封面等）原样保留（默认）
                    "after-toc"=只调整目录之后，目录本身也不动
                    "all"=全文调整
    number_headings 章节标题绑定自动编号，并删掉手打编号
    number_captions 题注改为 SEQ 域自动编号，正文引用改为 REF 域
    update_fields   在 settings.xml 置 updateFields（打开时自动更新目录）
    toc_style       "body-like"=目录样式对齐正文（默认）；"keep"=不动 Word 的目录样式
    """
    if spec.get("missing"):
        raise ValueError(
            "规范文件存在缺失映射（%s），套用会静默降级 —— 请先修正规范或模板。"
            % "、".join("%s->%s" % (m.get("role"), m.get("style")) for m in spec["missing"]))

    target_path = os.path.abspath(target_path)
    out_path = os.path.abspath(out_path)
    pkg = DocxPackage(target_path)
    struct_before = R.count_structure(pkg)
    styles = StyleTable(pkg.styles_root)

    role_specs = spec.get("roles") or {}
    if only_roles:
        role_specs = {k: v for k, v in role_specs.items() if k in only_roles}

    # toc_style="keep"：连"目录条目 / 目录标题"这两个角色也一并跳过。
    #
    # 用户口径（实测反馈）：**目录格式原样不动，最后刷新一次目录域就行**。
    # 只要还允许给目录段落套 RF_目录条目，就会有两处副作用：
    #   ① `_set_para_style` 会清掉段落自己的制表位（引导点就没了）；
    #   ② 一旦最后的域刷新失败/被跳过，目录就永久留下一份被改过的格式。
    # 直接不碰它，是唯一能保证"目录完全没变"的做法。
    if toc_style == "keep":
        for _r in (R.ROLE_TOC_ENTRY, R.ROLE_TOC_TITLE):
            role_specs.pop(_r, None)

    root = _ensure_styles(pkg)
    # 目录条目的"标题…………页码"引导点来自制表位；段落改挂 RF 样式后
    # 直接格式会被清掉，所以必须把制表位补进 RF_目录条目 样式本身。
    toc_tabs = copy_toc_tab_stops(root)
    role_style: dict = {}
    for i, role in enumerate(R.ROLE_ORDER, start=1):
        d = role_specs.get(role)
        if not d:
            continue
        sid = "%s%d" % (prefix, i)
        # 标题角色**必须**有大纲级别，否则 TOC \o "1-3" 收不到它们、目录会变空。
        # 源文档常常没声明 outlineLvl（实测某报告一级标题仅 1% 声明了它），
        # 所以这里按角色强制给值，而不是沿用规范的 null。
        lvl = A.HEADING_LEVELS.get(role, d.get("outline_level"))
        if role in (R.ROLE_ATTACH, R.ROLE_APPENDIX) and lvl is None:
            # 附件/附录标题通常也会出现在目录里；给一个一级大纲级别，
            # 但不纳入 number_headings 的自动编号（HEADING_LEVELS 不动）。
            lvl = 0
        _role_tabs = None
        if role == R.ROLE_TOC_ENTRY:
            _role_tabs = toc_tabs or _tabs_from_spec(d.get("tabs"))
        elif d.get("tabs"):
            _role_tabs = _tabs_from_spec(d.get("tabs"))
        _upsert_style(root, sid, "%s_%s" % (prefix, role), d, outline_level=lvl,
                      tabs=_role_tabs)
        role_style[role] = {"style_id": sid, "style_name": "%s_%s" % (prefix, role),
                            "describe": d.get("describe", "")}

    # 目录分级格式：toc 1/2/3 分别取模板中识别出的各级格式；未提供级别时回退到
    # 统一的「目录条目」角色，保持旧规范兼容。
    toc_level_style: dict = {}
    _toc_levels = ((spec.get("parts") or {}).get("toc") or {}).get("levels") or {}
    if role_specs.get(R.ROLE_TOC_ENTRY) and toc_style != "keep":
        for _lvl_key in sorted(_toc_levels, key=lambda x: int(x)):
            try:
                _lvl = int(_lvl_key)
            except (TypeError, ValueError):
                continue
            _d = _toc_levels[_lvl_key]
            _sid = "%sT%d" % (prefix, _lvl)
            _ltabs = toc_tabs or _tabs_from_spec(_d.get("tabs"))
            _upsert_style(root, _sid, "%s_目录条目%d" % (prefix, _lvl), _d,
                          tabs=_ltabs)
            toc_level_style[_lvl] = {
                "style_id": _sid,
                "style_name": "%s_目录条目%d" % (prefix, _lvl),
                "describe": _d.get("describe", ""),
            }
    _toc_level_by_key = {}
    for _te in ((((spec.get("parts") or {}).get("toc") or {}).get("entries")) or []):
        _tk = _toc_entry_key(_te.get("text") or "")
        if _tk:
            try:
                _toc_level_by_key[_tk] = int(_te.get("level") or 1)
            except (TypeError, ValueError):
                _toc_level_by_key[_tk] = 1
    pkg.mark_dirty("word/styles.xml")

    if not role_style:
        raise ValueError("规范里没有任何可套用的角色，请检查 spec.json 的 roles")

    _heading_scheme = ((spec.get("parts") or {}).get("heading_numbering") or {})
    _heading_level_of = {R.ROLE_HEADING1: 1, R.ROLE_HEADING2: 2,
                         R.ROLE_HEADING3: 3, R.ROLE_HEADING4: 4}

    def _filter_heading_scheme(_nodes):
        """把编号形态不符合模板标题方案的短段落降回正文（如「5、侏罗系」）。"""
        if not _heading_scheme:
            return 0
        _n = 0
        _blocked_level = 0
        for _node in _nodes:
            if _node.kind != "p":
                continue
            _lvl = _heading_level_of.get(_node.role)
            if not _lvl:
                continue
            if _blocked_level and _lvl > _blocked_level:
                # 上级标题本来是正文列表（如「1、震旦系」），它下面的
                # 「（1）…」等也不应当被提升为四级标题。
                _node.role = R.ROLE_BODY
                _node.level = 0
                _node.number = ""
                _n += 1
                continue
            _blocked_level = 0
            if NUM.heading_allowed(_lvl, _node.text or "", _heading_scheme) is False:
                _node.role = R.ROLE_BODY
                _node.level = 0
                _node.number = ""
                _blocked_level = _lvl
                _n += 1
        return _n

    # 角色归属与目录边界（都在改段落之前算，避免自己的改动影响判定）
    nodes, _items = R.collect_role_items(pkg, styles)
    _filter_heading_scheme(nodes)
    toc_start = R.toc_start_index(pkg)
    toc_end = R.toc_end_index(pkg)
    if toc_start >= 0 and toc_end < toc_start:
        toc_end = toc_start
    if scope == "from-toc":
        scope_from = toc_start if toc_start >= 0 else 0
    elif scope == "after-toc":
        scope_from = toc_end + 1 if toc_end >= 0 else 0
    else:
        scope_from = 0
    # 封面默认“保留原版式”：即使 scope=all，也不改封面以前的块；
    # 封面格式由 parts 单独另存为「封面_标题1」等样式。
    cover_preserve_end = toc_start if toc_start >= 0 else None
    if cover_preserve_end is None:
        for _n in nodes:
            if _n.role in (R.ROLE_HEADING1, R.ROLE_ATTACH, R.ROLE_APPENDIX) \
                    and (_n.text or "").strip():
                cover_preserve_end = _n.index
                break
    if cover_mode == "preserve" and cover_preserve_end is not None:
        scope_from = max(scope_from, cover_preserve_end)
    preserved = sum(1 for n in nodes if n.index < scope_from)
    toc_styles = (sync_toc_styles(root, spec, indent_chars=toc_indent_chars)
                  if toc_style == "body-like" else [])
    if toc_styles:
        pkg.mark_dirty("word/styles.xml")

    applied: dict = {}
    all_paras = R.iter_all_paragraphs(pkg, nodes, styles)

    # ---- 先清掉"目录标题与 TOC 域之间"残留的手动目录条目 ----
    # 必须在归类/套样式**之前**做，否则这行会被当成正常的目录条目套上样式、
    # 并混进统计（实测勘查设计报告：目录开头多出一行「勘查部分」）。
    stale_toc = {}
    if drop_stale_toc:
        stale_toc = drop_stale_toc_lines(pkg)
        if stale_toc.get("removed"):
            nodes, _items = R.collect_role_items(pkg, styles)
            _filter_heading_scheme(nodes)
            all_paras = R.iter_all_paragraphs(pkg, nodes, styles)

    # ---- 列表编号：必须在套用样式**之前**做 ----
    # 1) 从格式源补回丢失的自动编号（目标文档常只剩纯文本）；
    # 2) 把手打的同序列编号并入同一个列表，统一编号机制。
    # 为什么提前：① 新挂上 numPr 的段落要按"列表项"的规则写**直接格式**，
    # 才能压过编号级别的悬挂缩进；② 手打前缀被剥掉之后必须**重新归类**，
    # 否则「（1）松散岩类孔隙潜水：」会一直留在旧的列表项角色上。
    list_stats = {}
    if copy_list_numbering:
        src_path = (spec.get("source") or {}).get("path")
        list_stats = LC.copy_list_numbering(pkg, src_path, all_paras,
                                            scope_from=scope_from)
        _uni = LC.unify_typed_numbering(pkg, all_paras, scope_from=scope_from)
        list_stats["unify"] = _uni
        if _uni.get("adopted"):
            nodes, _items = R.collect_role_items(pkg, styles)
            _filter_heading_scheme(nodes)
            all_paras = R.iter_all_paragraphs(pkg, nodes, styles)

    for it in all_paras:
        if it.index < scope_from:
            continue                      # 目录以前：原样不动
        info = role_style.get(it.role)
        if it.role == R.ROLE_TOC_ENTRY and toc_level_style:
            _lvl = (_toc_level_by_key.get(_toc_entry_key(it.text))
                    or R.toc_entry_level(it.style_name, it.text))
            info = toc_level_style.get(_lvl, info)
        if not info:
            continue
        # 标题不加直接格式（它们的编号来自样式，直接格式会盖住样式）；
        # 其余角色如果段落仍挂自动编号，需要把规范写成直接格式才能压过编号级别。
        sd = None if it.role in R.HEADING_ROLES else role_specs.get(it.role)
        _set_para_style(it.elem, info["style_id"], strip=strip, spec_dict=sd)
        applied[it.role] = applied.get(it.role, 0) + 1

    # ---- 标题自带的自动编号：把编号级别的字符格式同步成标题样式 ----
    # 编号的字体/字号由 numbering.xml 的 lvl/rPr 决定，**优先级高于段落样式**。
    # 只套段落样式的话，标题文字变成 RF_一级标题（黑体二号），编号却还留在源文档
    # 那一套（常常没写 eastAsia / sz）—— 用户看到的就是「第一章」和后面的标题
    # 字体/字号不一致。
    num_font_stats: dict = {}
    _style_el_by_id = {s.get(q("styleId")): s for s in root.findall(q("style"))}
    for it in all_paras:
        if it.index < scope_from or it.role not in R.HEADING_ROLES:
            continue
        info = role_style.get(it.role)
        if not info:
            continue
        ppr = it.elem.find(q("pPr"))
        npr = ppr.find(q("numPr")) if ppr is not None else None
        if npr is None:
            continue
        numid = npr.find(q("numId"))
        if numid is None:
            continue
        ilvl = npr.find(q("ilvl"))
        se = _style_el_by_id.get(info["style_id"])
        if se is None:
            continue
        if A.sync_level_rpr_from_style(
                pkg, numid.get(q("val")),
                ilvl.get(q("val")) if ilvl is not None else "0", se):
            num_font_stats[it.role] = num_font_stats.get(it.role, 0) + 1

    # 目标文档里没有出现的角色 —— 必须报出来（否则等于"静默漏排"）
    missing_in_target = [r for r in role_style if not applied.get(r)]

    # 反向漏排：目标文档里**识别到了、但规范里没有**的角色，会原样保留。
    # 不报出来的话，用户会以为"整篇都排过了"（实测：某报告里有 6 段"（1）…"被
    # 识别为四级标题，而格式源里没有四级标题，于是这 6 段静默不动）。
    uncovered_roles = {}
    for it in all_paras:
        if it.index < scope_from:
            continue
        if it.role in role_style or it.role in (R.ROLE_EMPTY, R.ROLE_OTHER):
            continue
        if (it.text or "").strip():
            uncovered_roles[it.role] = uncovered_roles.get(it.role, 0) + 1

    # ---- 图片规范化：浮动图转嵌入式，含图段落居中且无缩进 ----
    img_stats = {}
    if normalize_images:
        img_stats = IMG.normalize_images(all_paras, scope_from=scope_from)
        pkg.mark_dirty("word/document.xml")

    # ---- 自动编号与题注（都在范围内的段落上做）----
    num_stats, cap_stats = {}, {}
    cap_chapter_warning = ""
    _part_aware = any(
        R.is_part_heading(n.text) for n in nodes
        if n.index >= scope_from and n.kind == "p"
        and n.role == R.ROLE_HEADING1)
    _parts_spec = spec.get("parts") or {}
    _caption_scheme = _parts_spec.get("caption_numbering") or {}
    if number_headings:
        _levels = None
        _strips = None
        if _heading_scheme and not _part_aware:
            _maxlvl = max(
                [A.HEADING_LEVELS[r] for r in role_style if r in A.HEADING_LEVELS]
                or [0])
            _scheme_levels = _heading_scheme.get("levels") or {}
            _levels = []
            for _i in range(_maxlvl + 1):
                _d = _scheme_levels.get(str(_i + 1))
                if _d and _d.get("numFmt") and _d.get("lvlText"):
                    _levels.append((_d["numFmt"], _d["lvlText"],
                                    bool(_d.get("isLgl")),
                                    _d.get("suff") or "space"))
                elif _i < len(A.DEFAULT_LEVELS):
                    _levels.append(tuple(A.DEFAULT_LEVELS[_i]) + ("space",))
                else:
                    _levels.append(("decimal",
                                    ".".join("%%%d" % j
                                             for j in range(1, _i + 2)),
                                    True, "space"))
            _strips = dict(A.STRIP_PATTERNS)
            for _role, _lvl0 in A.HEADING_LEVELS.items():
                _d = _scheme_levels.get(str(_lvl0 + 1))
                if not _d:
                    continue
                _pats = _d.get("strips") or (
                    [_d["strip"]] if _d.get("strip") else None)
                if _pats:
                    _strips[_role] = _pats if len(_pats) > 1 else _pats[0]
        num_stats = A.number_headings(pkg, root, role_style, nodes,
                                      scope_from=scope_from,
                                      part_aware=_part_aware,
                                      levels=_levels,
                                      strip_patterns=_strips)
    if number_captions:
        h1 = role_style.get(R.ROLE_HEADING1)
        if h1 is None:
            cap_stats = {"error": "规范里没有『一级标题』，无法生成按章编号的题注"}
        else:
            _fields_scheme = dict(_heading_scheme) if _heading_scheme else {
                "levels": {
                    "1": {"numFmt": "chineseCounting", "lvlText": "第%1章",
                          "isLgl": False},
                    "2": {"numFmt": "decimal", "lvlText": "%1.%2",
                          "isLgl": True},
                    "3": {"numFmt": "decimal", "lvlText": "%1.%2.%3",
                          "isLgl": True},
                    "4": {"numFmt": "decimal", "lvlText": "%1.%2.%3.%4",
                          "isLgl": True},
                }
            }
            _style_names = {}
            for _lvl, _role in ((1, R.ROLE_HEADING1),
                                (2, R.ROLE_HEADING2),
                                (3, R.ROLE_HEADING3),
                                (4, R.ROLE_HEADING4)):
                _info = role_style.get(_role)
                if _info:
                    _style_names[str(_lvl)] = _info["style_name"]
            _cap_scheme = dict(_caption_scheme or {})
            if _part_aware:
                _cap_scheme = {
                    "level": 1,
                    "sep": _caption_scheme.get("sep") or "-",
                    "reset_level": 1,
                    "source": _caption_scheme.get("source"),
                }
            else:
                _cap_scheme.setdefault("level", 1)
                _cap_scheme.setdefault("sep", "-")
                _cap_scheme.setdefault("reset_level", _cap_scheme["level"])
            _prefix_fields = None
            _chapter_field = False
            _literal_prefix = False
            if _heading_scheme:
                for _k, _d in (_heading_scheme.get("levels") or {}).items():
                    try:
                        _kl = int(_k)
                    except (TypeError, ValueError):
                        continue
                    if _kl >= 2 and _d.get("numFmt") != "decimal":
                        _literal_prefix = True
                        break
            if (caption_chapter == "auto" and number_headings
                    and not _part_aware and not _literal_prefix):
                _prefix_fields = NUM.caption_prefix_fields(
                    int(_cap_scheme.get("level") or 1),
                    _fields_scheme, _style_names)
                _chapter_field = bool(_prefix_fields)
            cap_stats = A.number_captions(
                pkg, all_paras, h1["style_name"], scope_from=scope_from,
                chapter_field=_chapter_field, part_aware=_part_aware,
                scheme=_cap_scheme, prefix_fields=_prefix_fields,
                heading_style_names=_style_names)
            if caption_chapter == "auto" and not _chapter_field:
                if _part_aware:
                    _why = "文档存在篇/章两级结构"
                elif not number_headings:
                    _why = "未启用标题自动编号"
                elif _literal_prefix:
                    _why = ("模板的三级标题使用中文序号（如 第一节/一、），"
                            "题注数字前缀按套用时的编号写入")
                else:
                    _why = "无法取得对应级别的标题样式或编号方案"
                cap_chapter_warning = (
                    "题注上级编号未使用自动域（%s）：当前按套用时的编号写入固定值，"
                    "插入/删除整章后需重新套用" % _why)
            elif cap_stats.get("refs"):
                cap_chapter_warning = (
                    "题注的上级编号已使用 STYLEREF 自动域；正文交叉引用的上级编号"
                    "仍按套用时的编号写入（WPS 对含 REF 域段落的 STYLEREF "
                    "\\* ARABIC 兼容性限制），插入/删除章/节后建议重新套用")
    # ---- 单位上标 / 地层代号下标补正（m2 -> m²、J3g -> J₃g）----
    # 必须放在**题注编号之后**（实测：题注编号会把"照片X-Y/图X-Y"这类交叉引用
    # 改写成 REF 域并重建这些段落的 run，把先前写好的上下标一起丢掉 ——
    # 35 处补正只剩 30 处，丢的正是含交叉引用的那 5 段）。
    # 逐 run 处理：不再整段跳过含域/含软连字符的段落。
    unit_stats = {}
    if fix_units:
        unit_stats = U.superscript_units(all_paras, scope_from=scope_from)
        unit_stats["subscript"] = U.subscript_stratigraphy(
            all_paras, scope_from=scope_from)
        pkg.mark_dirty("word/document.xml")

    # ---- 角色内"强调"（加粗/斜体）逐段还原格式源 ----
    # 同样必须放在所有"会重建 run"的步骤**之后**，
    # 否则刚写上的直接格式会被重建出来的 run 丢掉。
    emph_stats = {}
    if align_emphasis:
        emph_stats = apply_emphasis_by_text(all_paras, role_specs,
                                            scope_from=scope_from)

    if update_fields:
        A.set_update_fields(pkg)

    # ---- 章节分节：每章从新页开始 ----
    sect_stats = {}
    if chapter_section_breaks:
        # 去重跑**两次**：插入新分节符之后可能又和已有的连在一起
        # （两个分节符之间只有空段落 → 空节 → 空白页），所以插入后再清一遍。
        #
        # **范围严格限定在 scope 之内（目录及其之后）** —— 目录以前
        # （封面/扉页/签署栏/评审意见/专家组名单）一律不动。
        # 实测踩坑：早先这里传 scope_from=0，把封面区一个"携带下一页分节符的
        # 空段落"当成冗余分节符删掉了 —— 结果「评审意见」上移一页、那张空白页
        # 跟着挪到评审意见后面，用户看到的就是"目录以前的版式被改了"，
        # 而且空白页一张没少（只是换了位置），纯属负收益。
        # 目录之前的同类问题只**统计并提示**，不修改。
        # `clean_pre_toc=True` 时才连目录以前一起清（默认关，尊重"目录以前不变"）
        _sec = 0 if clean_pre_toc else scope_from
        deduped = dedupe_section_breaks(all_paras, scope_from=_sec)
        sect_stats = insert_chapter_section_breaks(pkg, all_paras,
                                                   scope_from=scope_from)
        _aps2 = R.iter_all_paragraphs(pkg, R.build_outline(pkg),
                                      StyleTable(pkg.styles_root))
        deduped += dedupe_section_breaks(_aps2, scope_from=_sec)
        pb = (strip_page_breaks_near_sections(all_paras, scope_from=_sec)
              + strip_page_breaks_near_sections(_aps2, scope_from=_sec))
        sect_stats["deduped"] = deduped
        sect_stats["page_breaks_removed"] = pb
        # 最终自检：所有改动做完后再清一次，并报出仍有残留的位置
        _aps3 = R.iter_all_paragraphs(pkg, R.build_outline(pkg),
                                      StyleTable(pkg.styles_root))
        sect_stats["page_breaks_removed"] += strip_page_breaks_near_sections(
            _aps3, scope_from=_sec)
        sect_stats["page_breaks_left"] = count_page_breaks_near_sections(
            _aps3, scope_from=scope_from)
        # 目录以前的同类问题：只报不改（用户要求"目录以前不变化"）
        sect_stats["pre_toc_left"] = count_page_breaks_near_sections(
            _aps3, scope_from=0)
        # 分节边界变了 → 手工起始页码全部失效，交给 Word 连续编号
        sect_stats["pgnum_reset"] = reset_page_numbering(pkg)
        pkg.mark_dirty("word/document.xml")

    # ---- 页码从正文（第一章）第一页起算 ----
    # 必须在分节/分页都定型之后做；放在 prune 之前。
    pn_stats: dict = {}
    if page_number_from_body:
        _aps4 = R.iter_all_paragraphs(pkg, R.build_outline(pkg),
                                      StyleTable(pkg.styles_root))
        pn_stats = restart_page_numbering_at_body(
            pkg, _aps4, R.toc_end_index(pkg))

    # ---- 报告分部：页面设置 / 页眉页脚 / 封面样式 / 表格格式 ----
    parts_stats: dict = {}
    parts_error = ""
    try:
        from . import parts as PARTS
        parts_stats = PARTS.apply_parts(
            pkg, spec, cover_mode=cover_mode,
            capture_cover_styles=capture_cover_styles,
            apply_page_setup=apply_page_setup,
            apply_header_footer=apply_header_footer,
            apply_table_format=apply_table_format,
            table_style=table_style,
            header_odd_text=header_odd_text,
            header_even_text=header_even_text)
    except Exception as exc:
        parts_error = "%s: %s" % (type(exc).__name__, exc)

    # ---- 清理无用样式（放在最后：此时样式引用关系已定型）----
    prune_stats = {}
    if prune_styles:
        prune_stats = prune_unused_styles(pkg)

    # 文本框（w:txbxContent）里的段落不参与排版 —— 图内标注不应被正文格式覆盖。
    # 这是**设计选择**，但必须说清楚，否则会被当成"漏排"。
    textbox_paras = 0
    for _p in pkg.body.iter(q("p")):
        for _a in _p.iterancestors():
            if _a.tag == q("txbxContent"):
                textbox_paras += 1
                break

    pkg.mark_dirty("word/document.xml")
    pkg.save(out_path)
    struct_after = R.count_structure(DocxPackage(out_path))

    warns = []
    if scope == "from-toc":
        if toc_start >= 0:
            warns.append("范围限定：目录起始于第 %d 个块，其前 %d 个块（封面等）"
                         "保持原样未动；目录及其之后已调整" % (toc_start, preserved))
        else:
            warns.append("未找到目录，本次按全文范围排版")
    elif scope == "after-toc":
        if toc_end >= 0:
            warns.append("范围限定：目录域结束于第 %d 个块，其前 %d 个块（封面/目录）"
                         "保持原样未动" % (toc_end, preserved))
        else:
            warns.append("未找到目录域，本次按全文范围排版（--scope all 的效果）")
    if toc_styles:
        warns.append("Word/WPS 目录样式已对齐正文（%d 个：%s）"
                     % (len(toc_styles), "、".join(toc_styles[:8])
                        + ("…" if len(toc_styles) > 8 else "")))
    if missing_in_target:
        warns.append("目标文档中没有识别到这些角色的段落，未套用：%s"
                     % "、".join(missing_in_target))
    if uncovered_roles:
        warns.append("目标文档识别到、但规范里没有这些角色，已保持原样未动：%s"
                     % "、".join("%s×%d" % (k, v) for k, v in
                                 sorted(uncovered_roles.items(), key=lambda x: -x[1])))
    # 规范没写对齐方式的角色：生成的 RF 样式 basedOn Normal，实际对齐就由
    # **目标文档的 Normal** 决定 —— "模板里明明是两端对齐，成品却变成左对齐"
    # 正是这么来的（前端自定义格式档案原先根本没有"对齐方式"这一项）。
    # 这种事必须报出来，不能静默。
    align_missing = sorted(r for r, d in role_specs.items()
                           if d and not str(d.get("align") or "").strip())
    if align_missing:
        warns.append("规范里未指定对齐方式，这些角色会沿用目标文档默认（可能变成左对齐）：%s"
                     "；请在模板或自定义格式里补上「两端对齐 / 居中 / 左对齐」"
                     % "、".join(align_missing))
    if num_font_stats:
        warns.append("标题自带自动编号的字符格式已同步为标题样式（%s），"
                     "避免「第一章」这类编号与标题文字字体/字号不一致"
                     % "、".join("%s×%d" % (k, v)
                                 for k, v in sorted(num_font_stats.items())))
    if page_number_from_body:
        if pn_stats.get("ok"):
            warns.append("页码已设为从正文第一页起算（起始位置：「%s」所在节 start=1）"
                         % pn_stats.get("at", ""))
        else:
            warns.append("未能设置「正文页码从 1 开始」：%s" % pn_stats.get("reason", "未知原因"))
    if parts_error:
        warns.append("报告分部套用失败：%s" % parts_error)
    if parts_stats:
        if (parts_stats.get("page_setup") or {}).get("sections"):
            warns.append("页面设置已按模板套用到正文起 %d 个节"
                         % parts_stats["page_setup"]["sections"])
        if (parts_stats.get("header_footer") or {}).get("parts"):
            warns.append("页眉页脚已按模板生成 %d 个部件并应用到正文起 %d 个节"
                         % (parts_stats["header_footer"].get("parts", 0),
                            parts_stats["header_footer"].get("sections", 0)))
        for _w in parts_stats.get("warnings") or []:
            warns.append(_w)
    if textbox_paras:
        warns.append("文本框（图形内标注）里的 %d 段不参与排版（设计如此，避免覆盖图内文字）"
                     % textbox_paras)
    if cap_chapter_warning:
        warns.append(cap_chapter_warning)
    if spec.get("warnings"):
        warns.extend(spec["warnings"])
    for k in ("paragraphs", "tables", "images"):
        if struct_after[k] < struct_before[k]:
            warns.append("结构异常：%s 由 %d 变为 %d" % (k, struct_before[k], struct_after[k]))

    return {
        "output": out_path,
        "role_style": role_style,
        "applied": applied,
        "applied_total": sum(applied.values()),
        "scope": scope,
        "toc_start": toc_start,
        "toc_end": toc_end,
        "toc_styles": toc_styles,
        "preserved_blocks": preserved,
        "missing_in_target": missing_in_target,
        "uncovered_roles": uncovered_roles,
        "textbox_paras": textbox_paras,
        "numbering": num_stats,
        "captions": cap_stats,
        "images": img_stats,
        "units": unit_stats,
        "list_numbering": list_stats,
        "emphasis": emph_stats,
        "stale_toc": stale_toc,
        "sections": sect_stats,
        "parts": parts_stats,
        "styles_pruned": prune_stats,
        "structure_before": struct_before,
        "structure_after": struct_after,
        "strip_direct": strip,
        "warnings": warns,
    }
