# -*- coding: utf-8 -*-
"""
report-format —— 报告分部识别与套用。

早期引擎只有“角色”（正文/标题/题注…），没有“报告分部”：
  * 页面设置（纸张、页边距、页眉/页脚距、装订线）只当分节符附属物；
  * 页眉 / 页脚（奇偶页、首页不同、页码域、下划线）完全不识别也不套用；
  * 封面只识出“封面标题/副标题”，无法把封面各段另存为“封面_标题1”这类样式；
  * 表格只处理“表格文字”，不识别表格级边框/对齐/续表表头；
  * 公式（OMML）没有独立角色；
  * 图清单、表清单、附件、附录、章节目录层级等分部没有专门结构。

本模块按“报告分部”识别模板，并把结果写入 spec["parts"]；
套用时只应用模板中确实存在的分部格式（缺失的才由 supplement 补），
不把某一份整理稿当最终硬规范。
"""
from __future__ import annotations

import copy
import json
import os
import posixpath
import re
from collections import Counter

from lxml import etree

from .ooxml import (DocxPackage, StyleTable, q, mq, W, R as REL_NS,
                    para_text, parse_ppr, effective_fmt, effective_run_of)

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PR_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
R_ID = "{%s}id" % REL_NS
R_TYPE = "{%s}type" % REL_NS

PART_HEADER_CT = ("application/vnd.openxmlformats-officedocument."
                  "wordprocessingml.header+xml")
PART_FOOTER_CT = ("application/vnd.openxmlformats-officedocument."
                  "wordprocessingml.footer+xml")
HEADER_REL = ("http://schemas.openxmlformats.org/officeDocument/2006/"
              "relationships/header")
FOOTER_REL = ("http://schemas.openxmlformats.org/officeDocument/2006/"
              "relationships/footer")

_FMT_PARA_KEYS = (
    "align", "line_rule", "line_value", "space_before_pt", "space_after_pt",
    "space_before_lines", "space_after_lines",
    "first_line_indent_chars", "first_line_indent_pt",
    "hanging_indent_chars", "left_indent_chars", "outline_level",
)
_FMT_RUN_KEYS = (
    "cn_font", "en_font", "size_pt", "bold", "italic", "color", "underline",
)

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
_RPR_ORDER = (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath",
)
_SECTPR_ORDER = (
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
    "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
    "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
)
_TBLPR_ORDER = (
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
    "tblDescription", "tblPrChange",
)
_TRPR_ORDER = (
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
    "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden",
    "ins", "del", "trPrChange",
)
_BORDER_CHILDREN = ("top", "left", "bottom", "right", "insideH", "insideV")
_CELLMARGIN_CHILDREN = ("top", "left", "bottom", "right")


# ---------------------------------------------------------------- 基础工具

def _mk(tag: str, **attrs):
    el = etree.Element(q(tag))
    for k, v in attrs.items():
        if v is not None:
            el.set(q(k), str(v))
    return el


def _attr_dict(el) -> dict:
    if el is None:
        return {}
    return {k.split("}")[-1]: v for k, v in el.attrib.items()}


def _blocks(pkg: DocxPackage) -> list:
    from . import roles as RR
    return list(RR.iter_block_elements(pkg.body))


def _sections(pkg: DocxPackage) -> list:
    """按文档顺序返回 sectPr 及其管辖的块范围（块序号与 roles 一致）。"""
    blocks = _blocks(pkg)
    secs = []
    start = 0
    for i, b in enumerate(blocks):
        sp = None
        if b.tag == q("p"):
            ppr = b.find(q("pPr"))
            if ppr is not None:
                sp = ppr.find(q("sectPr"))
        if sp is not None:
            secs.append({"sectPr": sp, "start": start, "end": i})
            start = i + 1
    final = pkg.body.find(q("sectPr"))
    if final is not None:
        secs.append({"sectPr": final, "start": start,
                     "end": max(start - 1, len(blocks) - 1)})
    return secs


def _locate(pkg: DocxPackage, styles: StyleTable = None) -> dict:
    """确定目录/封面/正文的块边界及正文所在节。"""
    from . import roles as RR
    styles = styles or StyleTable(pkg.styles_root)
    nodes = RR.build_outline(pkg, styles)
    toc_start = RR.toc_start_index(pkg)
    toc_end = RR.toc_end_index(pkg)
    if toc_start >= 0 and toc_end < toc_start:
        toc_end = toc_start
    body_min = toc_end + 1 if toc_end >= 0 else 0
    body_start = body_min
    for n in nodes:
        if n.index < body_min:
            continue
        if n.role in (RR.ROLE_HEADING1, RR.ROLE_ATTACH,
                      RR.ROLE_APPENDIX) and (n.text or "").strip():
            body_start = n.index
            break
    cover_end = toc_start if toc_start >= 0 else body_start
    secs = _sections(pkg)
    body_section = None
    for si, sec in enumerate(secs):
        if (body_start is None) or (sec["start"] <= body_start <= sec["end"]):
            body_section = si
            break
    if body_section is None and secs:
        body_section = len(secs) - 1
    return {
        "styles": styles, "nodes": nodes, "blocks": _blocks(pkg),
        "toc_start": toc_start, "toc_end": toc_end,
        "body_start": body_start, "cover_end": cover_end,
        "sections": secs, "body_section": body_section,
    }


def _fmt_dict(eff) -> dict:
    """把 ParaFmt 转成与 role spec 同形状的格式字典（可被 writer 直接使用）。"""
    d = {k: getattr(eff, k) for k in _FMT_PARA_KEYS}
    d.update({
        "cn_font": eff.run.cn_font,
        "en_font": eff.run.en_font,
        "size_pt": eff.run.size_pt,
        "bold": eff.run.bold,
        "italic": eff.run.italic,
    })
    return d


def _runfmt_dict(rf) -> dict:
    return {k: getattr(rf, k) for k in _FMT_RUN_KEYS
            if getattr(rf, k) is not None}


def _describe(fmt: dict) -> str:
    from .profile import _to_parafmt
    try:
        return _to_parafmt(fmt).describe()
    except Exception:
        return ""


# ---------------------------------------------------------------- 封面

_COVER_KEYS = (
    "align", "line_rule", "line_value", "space_before_pt", "space_after_pt",
    "first_line_indent_chars", "first_line_indent_pt",
    "hanging_indent_chars", "left_indent_chars",
    "cn_font", "en_font", "size_pt", "bold", "italic",
)


def _cover_sig(fmt: dict):
    return tuple(str(fmt.get(k)) for k in _COVER_KEYS)


def cover_groups(pkg: DocxPackage, spec: dict, loc: dict = None) -> dict:
    """把封面区段落按“实际生效格式”聚类，返回分组的格式与示例。"""
    from . import roles as RR
    loc = loc or _locate(pkg)
    styles = loc["styles"]
    blocks = loc["blocks"]
    role_by_index = {n.index: n.role for n in loc.get("nodes") or []}
    base = spec.get("base_size_pt") or 12.0
    groups = []
    by_sig = {}
    for i, b in enumerate(blocks):
        if i >= loc["cover_end"] or b.tag != q("p"):
            continue
        txt = para_text(b).strip()
        if not txt:
            continue
        eff = effective_fmt(parse_ppr(b.find(q("pPr"))), styles, b)
        fmt = _fmt_dict(eff)
        fmt.pop("outline_level", None)
        sig = _cover_sig(fmt)
        if sig not in by_sig:
            g = {"format": fmt, "count": 0, "examples": [],
                 "blocks": [], "texts": [],
                 "role": role_by_index.get(i, "")}
            by_sig[sig] = g
            groups.append(g)
        g = by_sig[sig]
        g["count"] += 1
        g["blocks"].append(i)
        g["texts"].append(txt[:80])
        if len(g["examples"]) < 3:
            g["examples"].append(txt[:60])

    counters = {}
    items = []
    for g in groups:
        fmt = g["format"]
        size = fmt.get("size_pt") or base
        role = g.get("role")
        if role == RR.ROLE_COVER_TITLE:
            label = "标题"
        elif role == RR.ROLE_COVER_SUB:
            label = "副标题"
        elif size >= base + 4:
            label = "标题"
        elif fmt.get("align") == "center":
            label = "副标题"
        else:
            label = "文字"
        counters[label] = counters.get(label, 0) + 1
        g["style_name"] = "封面_%s%d" % (label, counters[label])
        g["describe"] = _describe(fmt)
        for bi, tx in zip(g["blocks"], g["texts"]):
            items.append({"block": bi, "style_name": g["style_name"],
                          "text": tx})
    out_groups = []
    for g in groups:
        out_groups.append({
            "style_name": g["style_name"], "format": g["format"],
            "count": g["count"], "examples": g["examples"],
            "describe": g.get("describe", ""),
        })
    return {"present": bool(items), "paragraph_count": len(items),
            "style_count": len(out_groups), "styles": out_groups,
            "items": items, "source": "template"}


# ---------------------------------------------------------------- 表格式

def _style_chain(styles: StyleTable, style_id: str) -> list:
    chain = []
    seen = set()
    sid = style_id
    while sid and sid not in seen:
        seen.add(sid)
        sd = styles.get(sid)
        if sd is None:
            break
        chain.append(sd)
        sid = sd.based_on
    return list(reversed(chain))


def _attrs_dict(el) -> dict:
    return _attr_dict(el)


def _merge_table_style_props(styles: StyleTable, style_id: str) -> dict:
    """从表格样式 basedOn 链中读出边框/单元格边距等（供没有直接格式的表格用）。"""
    props: dict = {}
    for sd in _style_chain(styles, style_id):
        raw = sd.raw
        if raw is None:
            continue
        tp = raw.find(q("tblPr"))
        if tp is None:
            continue
        for tag in ("tblBorders", "tblCellMar"):
            el = tp.find(q(tag))
            if el is None:
                continue
            merged = dict(props.get(tag) or {})
            for child in el:
                merged[child.tag.split("}")[-1]] = _attr_dict(child)
            props[tag] = merged
        for tag in ("tblW", "jc", "tblInd", "tblLayout"):
            el = tp.find(q(tag))
            if el is not None:
                props[tag] = _attr_dict(el)
    return props


def _extract_table_format(table, pkg: DocxPackage, styles: StyleTable):
    tblPr = table.find(q("tblPr"))
    fmt: dict = {}
    if tblPr is not None:
        for tag in ("tblStyle", "tblW", "jc", "tblInd", "tblLayout"):
            el = tblPr.find(q(tag))
            if el is not None:
                fmt[tag] = _attr_dict(el)
        for tag in ("tblBorders", "tblCellMar"):
            el = tblPr.find(q(tag))
            if el is not None:
                fmt[tag] = {child.tag.split("}")[-1]: _attr_dict(child)
                            for child in el}
    style_id = (fmt.get("tblStyle") or {}).get("val")
    style_props = _merge_table_style_props(styles, style_id) if style_id else {}
    for tag in ("tblBorders", "tblCellMar"):
        if tag not in fmt and style_props.get(tag):
            fmt[tag] = style_props[tag]
    for tag in ("tblW", "jc", "tblInd", "tblLayout"):
        if tag not in fmt and style_props.get(tag):
            fmt[tag] = style_props[tag]
    fmt.pop("tblStyle", None)          # 表格样式名不直接套用，避免目标没有该样式
    rows = table.findall(q("tr"))
    header_repeat = False
    header_bottom = {}
    if rows:
        trPr = rows[0].find(q("trPr"))
        if trPr is not None:
            th = trPr.find(q("tblHeader"))
            if th is not None:
                v = th.get(q("val"))
                header_repeat = v is None or str(v).lower() not in (
                    "0", "false", "off")
        # 三线表常见的“表头行下方细线”常写在首行单元格 tcBorders/bottom
        first_cell = rows[0].find(q("tc"))
        tc_pr = first_cell.find(q("tcPr")) if first_cell is not None else None
        tcb = tc_pr.find(q("tcBorders")) if tc_pr is not None else None
        if tcb is not None:
            for tag in ("top", "bottom"):
                el = tcb.find(q(tag))
                if el is not None:
                    header_bottom[tag] = _attr_dict(el)
    if header_repeat:
        fmt["header_repeat"] = True
    if header_bottom:
        fmt["header_row_borders"] = header_bottom
    return fmt or None


def _format_signature(fmt) -> str:
    return json.dumps(fmt, ensure_ascii=False, sort_keys=True)


def extract_table_part(pkg: DocxPackage, loc: dict) -> dict:
    styles = loc["styles"]
    body_start = loc.get("body_start") or 0
    cand = []
    for i, b in enumerate(loc["blocks"]):
        if i < body_start or b.tag != q("tbl"):
            continue
        fmt = _extract_table_format(b, pkg, styles)
        if fmt is not None:
            cand.append(fmt)
    if not cand:
        return {"count": 0, "format": None, "source": None,
                "variants": 0}
    c = Counter(_format_signature(f) for f in cand)
    sig, n = c.most_common(1)[0]
    # 取一份实际字典
    best = next(f for f in cand if _format_signature(f) == sig)
    return {"count": len(cand), "format": best, "source": "template",
            "matched": n, "variants": len(c)}


# ---------------------------------------------------------------- 页面 / 页眉页脚

def _rels(pkg: DocxPackage, rels_part: str) -> dict:
    try:
        root = pkg.xml(rels_part)
    except KeyError:
        return {}
    out = {}
    for r in root.findall("{%s}Relationship" % PR_NS):
        out[r.get("Id")] = {"type": r.get("Type") or "",
                            "target": r.get("Target") or "",
                            "mode": r.get("TargetMode") or ""}
    return out


def _rel_part_name(base_dir: str, target: str) -> str:
    if not target:
        return ""
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(base_dir, target))


def _settings_flag(pkg: DocxPackage, tag: str) -> bool:
    try:
        root = pkg.xml("word/settings.xml")
    except KeyError:
        return False
    el = root.find(q(tag))
    if el is None:
        return False
    v = el.get(q("val"))
    return v is None or str(v).lower() not in ("0", "false", "off")


def _sect_flag(sp, tag: str) -> bool:
    el = sp.find(q(tag)) if sp is not None else None
    if el is None:
        return False
    v = el.get(q("val"))
    return v is None or str(v).lower() not in ("0", "false", "off")


def _resolve_hf_part(pkg, sections, body_idx, kind_tag, type_name, rels):
    if body_idx is None:
        return None, None
    for j in range(body_idx, -1, -1):
        sp = sections[j]["sectPr"]
        for ref in sp.findall(q(kind_tag)):
            if (ref.get(q("type")) or "default") != type_name:
                continue
            rid = ref.get(R_ID)
            rel = rels.get(rid)
            if rel is None:
                continue
            return _rel_part_name("word", rel["target"]), rid
    return None, None


def _style_ppr_extras(p, styles: StyleTable):
    """取段落样式链 + 直接 pPr 的制表位/边框（这两种属性不在 ParaFmt 里）。"""
    ppr = p.find(q("pPr"))
    ps = ppr.find(q("pStyle")) if ppr is not None else None
    tabs = None
    borders = {}
    if ps is not None and ps.get(q("val")):
        for sd in _style_chain(styles, ps.get(q("val"))):
            if sd.raw is None:
                continue
            sppr = sd.raw.find(q("pPr"))
            if sppr is None:
                continue
            t = sppr.find(q("tabs"))
            if t is not None:
                tabs = [_attr_dict(x) for x in t.findall(q("tab"))]
            pb = sppr.find(q("pBdr"))
            if pb is not None:
                for child in pb:
                    borders[child.tag.split("}")[-1]] = _attr_dict(child)
    if ppr is not None:
        t = ppr.find(q("tabs"))
        if t is not None:
            tabs = [_attr_dict(x) for x in t.findall(q("tab"))]
        pb = ppr.find(q("pBdr"))
        if pb is not None:
            for child in pb:
                borders[child.tag.split("}")[-1]] = _attr_dict(child)
    return tabs or [], borders


def _collect_runs(node):
    """按文档顺序产出 run 与 fldSimple（不进入嵌套文本框）。"""
    for ch in node:
        if ch.tag == q("r"):
            yield "r", ch
        elif ch.tag == q("fldSimple"):
            yield "fldSimple", ch
        elif ch.tag in (q("pPr"), q("bookmarkStart"), q("bookmarkEnd"),
                        q("proofErr"), q("commentRangeStart"),
                        q("commentRangeEnd"), q("permStart"), q("permEnd")):
            continue
        elif ch.tag in (q("hyperlink"), q("smartTag"), q("ins"),
                        q("sdt"), q("sdtContent"), q("fldChar")):
            yield from _collect_runs(ch)
        elif ch.tag == mq("oMath") or ch.tag == mq("oMathPara"):
            continue
        else:
            # 其他容器（内容控件等）若含 run 就继续往下找
            if ch.find(".//" + q("r")) is not None:
                yield from _collect_runs(ch)


def _run_text(r) -> str:
    return "".join((t.text or "") for t in r.iter()
                   if t.tag in (q("t"), mq("t")))


def _hf_segments(p, pfmt, styles: StyleTable) -> list:
    segs = []
    state = 0              # 0 正常, 1 域代码, 2 域结果
    instr, cached, fld_fmt = [], [], None

    def add_text(text, fmt):
        if not text:
            return
        if segs and segs[-1].get("type") == "text" and segs[-1].get("format") == fmt:
            segs[-1]["text"] += text
        else:
            segs.append({"type": "text", "text": text, "format": fmt})

    def add_tab():
        segs.append({"type": "tab"})

    def flush_field():
        nonlocal state, instr, cached, fld_fmt
        if state == 0:
            return
        segs.append({
            "type": "field",
            "instr": "".join(instr).strip(),
            "cached": "".join(cached),
            "format": fld_fmt or {},
        })
        state, instr, cached, fld_fmt = 0, [], [], None

    for kind, el in _collect_runs(p):
        if kind == "fldSimple":
            instr_text = el.get(q("instr")) or ""
            fmt = {}
            text_parts = []
            for rr in el.iter(q("r")):
                rf = effective_run_of(rr, pfmt.run, styles)
                if not fmt:
                    fmt = _runfmt_dict(rf)
                text_parts.append(_run_text(rr))
            segs.append({"type": "field", "instr": instr_text.strip(),
                         "cached": "".join(text_parts), "format": fmt})
            continue
        # w:r
        rf = effective_run_of(el, pfmt.run, styles)
        rfmt = _runfmt_dict(rf)
        for ch in el:
            if ch.tag == q("fldChar"):
                t = ch.get(q("fldCharType"))
                if t == "begin":
                    flush_field()
                    state, instr, cached, fld_fmt = 1, [], [], None
                elif t == "separate":
                    state = 2
                elif t == "end":
                    flush_field()
            elif ch.tag == q("instrText"):
                if state == 1:
                    instr.append(ch.text or "")
                    if not fld_fmt:
                        fld_fmt = rfmt
            elif ch.tag == q("t"):
                text = ch.text or ""
                if state == 2:
                    cached.append(text)
                    fld_fmt = rfmt
                elif state == 1:
                    pass
                else:
                    add_text(text, rfmt)
            elif ch.tag == q("tab"):
                if state == 2:
                    cached.append("\t")
                else:
                    add_tab()
            elif ch.tag == q("br"):
                if state == 2:
                    cached.append("\n")
                else:
                    add_text("\n", rfmt)
    flush_field()
    return segs


def _extract_hf_part(pkg: DocxPackage, styles: StyleTable, part_name: str) -> dict:
    try:
        root = pkg.xml(part_name)
    except KeyError:
        return {}
    paras = []
    for p in root.findall(q("p")):
        pfmt = effective_fmt(parse_ppr(p.find(q("pPr"))), styles, p)
        tabs, borders = _style_ppr_extras(p, styles)
        fmt = _fmt_dict(pfmt)
        fmt.pop("outline_level", None)
        paras.append({
            "format": fmt,
            "tabs": tabs,
            "borders": borders,
            "segments": _hf_segments(p, pfmt, styles),
        })
    warnings = []
    if root.find(".//" + q("tbl")) is not None:
        warnings.append("页眉/页脚中识别到表格，当前版本只按文本段落重绘，表格不会带入")
    if (root.find(".//" + q("drawing")) is not None
            or root.find(".//" + q("pict")) is not None):
        warnings.append("页眉/页脚中识别到图片/图形，当前版本只按文本段落重绘，图片不会带入")
    return {"paragraphs": paras, "warnings": warnings, "part": part_name}


def extract_page_and_hf(pkg: DocxPackage, loc: dict) -> tuple:
    styles = loc["styles"]
    secs = loc["sections"]
    bi = loc.get("body_section")
    page: dict = {}
    hf: dict = {"headers": {}, "footers": {}, "present": False,
                "warnings": []}
    if bi is None or not secs:
        return page, hf
    sp = secs[bi]["sectPr"]
    pgsz = sp.find(q("pgSz"))
    pgmar = sp.find(q("pgMar"))
    if pgsz is not None:
        page["size"] = _attr_dict(pgsz)
    if pgmar is not None:
        page["margins"] = _attr_dict(pgmar)
    pgnum = sp.find(q("pgNumType"))
    if pgnum is not None and pgnum.get(q("fmt")):
        page["page_number_format"] = pgnum.get(q("fmt"))
    else:
        page["page_number_format"] = "decimal"
    page["title_page"] = _sect_flag(sp, "titlePg")
    even_refs = any((r.get(q("type")) or "") == "even"
                    for tag in ("headerReference", "footerReference")
                    for r in sp.findall(q(tag)))
    page["even_and_odd"] = _settings_flag(pkg, "evenAndOddHeaders") or even_refs
    page["mirror_margins"] = _settings_flag(pkg, "mirrorMargins")
    page["source"] = "template"
    rels = _rels(pkg, "word/_rels/document.xml.rels")
    for kind_tag, out_key in (("headerReference", "headers"),
                              ("footerReference", "footers")):
        for key, typ in (("odd", "default"), ("even", "even"),
                         ("first", "first")):
            part, _rid = _resolve_hf_part(pkg, secs, bi, kind_tag, typ, rels)
            if not part:
                continue
            content = _extract_hf_part(pkg, styles, part)
            if not content:
                continue
            hf[out_key][key] = content
            hf["warnings"].extend(content.get("warnings") or [])
            hf["present"] = True
    # 去重警告
    if hf["warnings"]:
        hf["warnings"] = list(dict.fromkeys(hf["warnings"]))
    if not hf["present"]:
        hf["even_and_odd"] = bool(page.get("even_and_odd"))
        hf["title_page"] = bool(page.get("title_page"))
    else:
        hf["even_and_odd"] = bool(page.get("even_and_odd"))
        hf["title_page"] = bool(page.get("title_page"))
    hf["source"] = "template" if hf["present"] else None
    return page, hf


# ---------------------------------------------------------------- 汇总提取

def extract_parts(pkg: DocxPackage, spec: dict) -> dict:
    """从模板提取分部信息，写入并返回 spec["parts"]。"""
    from . import roles as RR
    loc = _locate(pkg)
    styles = loc["styles"]
    nodes = loc["nodes"]
    items = RR.iter_all_paragraphs(pkg, nodes, styles)
    role_counts = Counter(it.role for it in items if (it.text or "").strip())

    cover = cover_groups(pkg, spec, loc)
    page, hf = extract_page_and_hf(pkg, loc)
    tables = extract_table_part(pkg, loc)

    toc_present = loc["toc_start"] >= 0
    toc_entries = role_counts.get(RR.ROLE_TOC_ENTRY, 0)
    toc_levels = {}
    toc_entry_list = []
    try:
        from . import profile as P
        by_level = {}
        for it in items:
            if it.role != RR.ROLE_TOC_ENTRY or not (it.text or "").strip():
                continue
            lvl = RR.toc_entry_level(it.style_name, it.text)
            by_level.setdefault(lvl, []).append(it)
        for lvl, group in sorted(by_level.items()):
            ds = P._profile_group(RR.ROLE_TOC_ENTRY, group,
                                  spec.get("base_size_pt") or 12.0,
                                  bool(spec.get("snap")), True, [])
            ds.pop("warnings", None)
            ds["level"] = lvl
            _tc = Counter()
            _tf = {}
            for _it in group:
                _tabs, _ = _style_ppr_extras(_it.elem, styles)
                _sig = json.dumps(_tabs, ensure_ascii=False, sort_keys=True)
                _tc[_sig] += 1
                _tf.setdefault(_sig, _tabs)
            if _tc:
                ds["tabs"] = _tf[_tc.most_common(1)[0][0]]
            toc_levels[str(lvl)] = ds
        for it in items:
            if it.role == RR.ROLE_TOC_ENTRY and (it.text or "").strip():
                toc_entry_list.append({
                    "text": it.text.strip(),
                    "level": RR.toc_entry_level(it.style_name, it.text),
                })
    except Exception as exc:
        spec.setdefault("warnings", []).append(
            "目录分级格式识别失败：%s: %s" % (type(exc).__name__, exc))
    fig_list = role_counts.get(RR.ROLE_FIG_LIST_ENTRY, 0)
    tab_list = role_counts.get(RR.ROLE_TAB_LIST_ENTRY, 0)
    chapters = role_counts.get(RR.ROLE_HEADING1, 0)
    attachments = [it.text.strip() for it in items
                   if it.role == RR.ROLE_ATTACH and (it.text or "").strip()]
    appendices = [it.text.strip() for it in items
                  if it.role == RR.ROLE_APPENDIX and (it.text or "").strip()]
    from .images import has_picture
    from . import numbering as NUM
    image_paras = 0
    for n in nodes:
        if n.kind == "p" and has_picture(n.elem):
            image_paras += 1

    parts = {
        "schema": 1,
        "cover": cover,
        "toc": {
            "present": toc_present,
            "entry_count": toc_entries,
            "levels": toc_levels,
            "entries": toc_entry_list,
            "title": next((it.text.strip() for it in items
                           if it.role == RR.ROLE_TOC_TITLE
                           and (it.text or "").strip()), ""),
        },
        "lists": {
            "figures": {"present": fig_list > 0, "entry_count": fig_list},
            "tables": {"present": tab_list > 0, "entry_count": tab_list},
        },
        "body": {
            "present": True,
            "chapter_count": chapters,
            "first_chapter": next((it.text.strip() for it in items
                                   if it.role == RR.ROLE_HEADING1
                                   and (it.text or "").strip()), ""),
        },
        "attachments": {"present": bool(attachments), "count": len(attachments),
                        "headings": attachments[:20]},
        "appendix": {"present": bool(appendices), "count": len(appendices),
                     "headings": appendices[:20]},
        "figures": {
            "caption_count": sum(role_counts.get(r, 0) for r in
                                 (RR.ROLE_FIG_CAPTION, RR.ROLE_PHOTO_CAPTION)),
            "image_paragraphs": image_paras,
        },
        "tables": tables,
        "formulas": {"count": role_counts.get(RR.ROLE_FORMULA, 0)},
        "page": page,
        "header_footer": hf,
        "heading_numbering": NUM.detect_heading_numbering(items),
        "caption_numbering": NUM.detect_caption_numbering(items),
    }
    spec["parts"] = parts
    return parts


# ---------------------------------------------------------------- 应用：XML 小工具

def _order_children(parent, order):
    have = {}
    extra = []
    for ch in list(parent):
        local = ch.tag.split("}")[-1]
        if local in order:
            have[local] = ch
            parent.remove(ch)
        else:
            extra.append(ch)
    # remove all handled, then reinsert in schema order
    for name in order:
        if name in have:
            parent.append(have[name])
    for el in have.values():
        if el.getparent() is not None:
            parent.remove(el)
    # The above loses ordering of repeated elements; sectPr is handled separately.
    return parent


def _set_child(parent, tag: str, element, order):
    """替换 parent 下唯一的 w:tag 子元素，并按 order 插入。"""
    for old in list(parent.findall(q(tag))):
        parent.remove(old)
    if element is not None:
        # 插到 order 中该 tag 后面第一个已存在的元素之前
        names = [ch.tag.split("}")[-1] for ch in parent]
        idx = len(parent)
        try:
            pos = order.index(tag) + 1
        except ValueError:
            pos = len(order)
        later = set(order[pos:])
        for i, ch in enumerate(parent):
            if ch.tag.split("}")[-1] in later:
                idx = i
                break
        parent.insert(idx, element)
    return parent


def _set_sect_prop(sp, tag: str, element):
    if tag in ("headerReference", "footerReference"):
        # 引用必须排在 sectPr 最前
        for old in list(sp.findall(q(tag))):
            sp.remove(old)
        if element is not None:
            sp.insert(0, element)
        return sp
    return _set_child(sp, tag, element, _SECTPR_ORDER)


def _make_pgsz(d: dict):
    if not d:
        return None
    el = etree.Element(q("pgSz"))
    for k in ("w", "h", "orient", "code"):
        if d.get(k) is not None:
            el.set(q(k), str(d[k]))
    return el


def _make_pgmar(d: dict):
    if not d:
        return None
    el = etree.Element(q("pgMar"))
    for k in ("top", "right", "bottom", "left", "header", "footer",
              "gutter"):
        if d.get(k) is not None:
            el.set(q(k), str(d[k]))
    return el


def _sect_add_ref(sp, kind: str, type_name: str, rid: str):
    tag = "headerReference" if kind == "header" else "footerReference"
    el = etree.Element(q(tag))
    el.set(q("type"), type_name)
    el.set(R_ID, rid)
    # header refs then footer refs, before footnotePr/...
    # 收集已有引用后按 header→footer、类型顺序重排
    refs = []
    for r in sp.findall(q("headerReference")) + sp.findall(q("footerReference")):
        if r.tag == q(tag) and r.get(q("type")) == type_name:
            sp.remove(r)
    # insert after existing header/footer refs
    idx = 0
    for i, ch in enumerate(sp):
        if ch.tag in (q("headerReference"), q("footerReference")):
            idx = i + 1
        else:
            break
    sp.insert(idx, el)
    return el


def _register_hf_part(pkg: DocxPackage, kind: str, root) -> str:
    """写入 word/headerN.xml 或 footerN.xml，注册关系和内容类型，返回 rId。"""
    n = 1
    prefix = "word/%s" % ("header" if kind == "header" else "footer")
    existing = set(pkg.parts.keys())
    while True:
        name = "%s%d.xml" % (prefix, n)
        if name not in existing:
            break
        n += 1
    pkg.parts[name] = etree.tostring(root, xml_declaration=True,
                                     encoding="UTF-8", standalone=True)
    pkg.order.append(name)

    # Content-Type override
    try:
        ct = pkg.xml("[Content_Types].xml")
        partname = "/" + name
        if not any(o.get("PartName") == partname
                   for o in ct.findall("{%s}Override" % CT_NS)):
            o = etree.SubElement(ct, "{%s}Override" % CT_NS)
            o.set("PartName", partname)
            o.set("ContentType",
                  PART_HEADER_CT if kind == "header" else PART_FOOTER_CT)
        pkg.mark_dirty("[Content_Types].xml")
    except KeyError:
        pass

    rels_part = "word/_rels/document.xml.rels"
    try:
        rels = pkg.xml(rels_part)
    except KeyError:
        rels = etree.Element("{%s}Relationships" % PR_NS, nsmap={None: PR_NS})
        pkg.parts[rels_part] = b""
        pkg.order.append(rels_part)
        pkg._xml[rels_part] = rels
    ids = {r.get("Id") for r in rels.findall("{%s}Relationship" % PR_NS)}
    rid = "rId1"
    if rid in ids:
        k = 2
        while ("rId%d" % k) in ids:
            k += 1
        rid = "rId%d" % k
    rel = etree.SubElement(rels, "{%s}Relationship" % PR_NS)
    rel.set("Id", rid)
    rel.set("Type", HEADER_REL if kind == "header" else FOOTER_REL)
    rel.set("Target", name.split("/", 1)[1])
    pkg.mark_dirty(rels_part)
    return rid


def _ensure_settings(pkg: DocxPackage):
    try:
        return pkg.xml("word/settings.xml")
    except KeyError:
        root = etree.Element(q("settings"), nsmap={"w": W})
        pkg.parts["word/settings.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True)
        pkg.order.append("word/settings.xml")
        pkg._xml["word/settings.xml"] = root
        try:
            ct = pkg.xml("[Content_Types].xml")
            if not any(o.get("PartName") == "/word/settings.xml"
                       for o in ct.findall("{%s}Override" % CT_NS)):
                o = etree.SubElement(ct, "{%s}Override" % CT_NS)
                o.set("PartName", "/word/settings.xml")
                o.set("ContentType",
                      "application/vnd.openxmlformats-officedocument."
                      "wordprocessingml.settings+xml")
                pkg.mark_dirty("[Content_Types].xml")
        except KeyError:
            pass
        rels_part = "word/_rels/document.xml.rels"
        try:
            rels = pkg.xml(rels_part)
            if not any(r.get("Type", "").endswith("/settings")
                       for r in rels.findall("{%s}Relationship" % PR_NS)):
                ids = {r.get("Id") for r in rels.findall("{%s}Relationship" % PR_NS)}
                k = 1
                while ("rId%d" % k) in ids:
                    k += 1
                r = etree.SubElement(rels, "{%s}Relationship" % PR_NS)
                r.set("Id", "rId%d" % k)
                r.set("Type", "http://schemas.openxmlformats.org/"
                      "officeDocument/2006/relationships/settings")
                r.set("Target", "settings.xml")
                pkg.mark_dirty(rels_part)
        except KeyError:
            pass
        pkg.mark_dirty("word/settings.xml")
        return root


def _set_settings_flag(pkg: DocxPackage, tag: str, enabled: bool):
    st = _ensure_settings(pkg)
    for old in st.findall(q(tag)):
        st.remove(old)
    if enabled:
        el = etree.Element(q(tag))
        st.insert(0, el)
        pkg.mark_dirty("word/settings.xml")


# ---------------------------------------------------------------- 应用：页眉页脚 XML

def _build_rpr_el(fmt: dict):
    rpr = etree.Element(q("rPr"))
    cn, en = fmt.get("cn_font"), fmt.get("en_font")
    if cn or en:
        rf = etree.Element(q("rFonts"))
        if en:
            rf.set(q("ascii"), en)
            rf.set(q("hAnsi"), en)
        if cn:
            rf.set(q("eastAsia"), cn)
        rpr.append(rf)
    if fmt.get("bold") is True:
        rpr.append(_mk("b"))
    elif fmt.get("bold") is False:
        rpr.append(_mk("b", val="0"))
    if fmt.get("italic") is True:
        rpr.append(_mk("i"))
    elif fmt.get("italic") is False:
        rpr.append(_mk("i", val="0"))
    if fmt.get("color") is not None:
        c = etree.Element(q("color"))
        c.set(q("val"), str(fmt["color"]))
        rpr.append(c)
    if fmt.get("size_pt") is not None:
        half = str(int(round(float(fmt["size_pt"]) * 2)))
        rpr.append(_mk("sz", val=half))
        rpr.append(_mk("szCs", val=half))
    if fmt.get("underline") is not None:
        rpr.append(_mk("u", val="single" if fmt["underline"] else "none"))
    return rpr


def _build_hf_ppr(fmt: dict, tabs: list, borders: dict):
    ppr = etree.Element(q("pPr"))
    if borders:
        pb = etree.Element(q("pBdr"))
        for name in ("top", "left", "bottom", "right", "between", "bar"):
            if name in borders:
                el = etree.Element(q(name))
                for k, v in borders[name].items():
                    el.set(q(k), str(v))
                pb.append(el)
        ppr.append(pb)
    if tabs:
        ts = etree.Element(q("tabs"))
        for t in tabs:
            te = etree.Element(q("tab"))
            for k, v in t.items():
                te.set(q(k), str(v))
            ts.append(te)
        ppr.append(ts)
    rule, val = fmt.get("line_rule"), fmt.get("line_value")
    sb, sa = fmt.get("space_before_pt"), fmt.get("space_after_pt")
    sbl, sal = fmt.get("space_before_lines"), fmt.get("space_after_lines")
    if (rule or val is not None or sb is not None or sa is not None
            or sbl is not None or sal is not None):
        sp = etree.Element(q("spacing"))
        if rule and val is not None:
            sp.set(q("line"), str(int(round(float(val) * (
                240 if rule == "auto" else 20)))))
            sp.set(q("lineRule"), rule)
        if sbl is not None:
            sp.set(q("beforeLines"),
                   str(int(round(float(sbl) * 100))))
        elif sb is not None:
            sp.set(q("before"), str(int(round(float(sb) * 20))))
        if sal is not None:
            sp.set(q("afterLines"),
                   str(int(round(float(sal) * 100))))
        elif sa is not None:
            sp.set(q("after"), str(int(round(float(sa) * 20))))
        ppr.append(sp)
    first = fmt.get("first_line_indent_chars")
    if first is None:
        first = fmt.get("first_line_indent_pt")
        first_pt = first is not None
    else:
        first_pt = False
    hang = fmt.get("hanging_indent_chars")
    left = fmt.get("left_indent_chars")
    if hang or first is not None or left is not None:
        ind = etree.Element(q("ind"))
        if hang:
            ind.set(q("hangingChars"), str(int(round(float(hang) * 100))))
        elif first is not None:
            if first_pt:
                ind.set(q("firstLine"), str(int(round(float(first) * 20))))
            else:
                ind.set(q("firstLineChars"), str(int(round(float(first) * 100))))
                if not first:
                    ind.set(q("firstLine"), "0")
        if left is not None:
            ind.set(q("leftChars"), str(int(round(float(left) * 100))))
            if not left:
                ind.set(q("left"), "0")
        ppr.append(ind)
    if fmt.get("align"):
        ppr.append(_mk("jc", val=fmt["align"]))
    return ppr


def _run_with_rpr(rpr, children):
    r = etree.Element(q("r"))
    if rpr is not None and len(rpr):
        r.append(copy.deepcopy(rpr))
    for ch in children:
        r.append(ch)
    return r


def _text_el(text: str):
    t = etree.Element(q("t"))
    t.set(XML_SPACE, "preserve")
    t.text = text
    return t


def _build_hf_paragraph(pspec: dict):
    p = etree.Element(q("p"))
    ppr = _build_hf_ppr(pspec.get("format") or {},
                        pspec.get("tabs") or [],
                        pspec.get("borders") or {})
    if len(ppr):
        p.append(ppr)
    for seg in pspec.get("segments") or []:
        typ = seg.get("type")
        if typ == "text":
            fmt = seg.get("format") or {}
            rpr = _build_rpr_el(fmt) if fmt else None
            p.append(_run_with_rpr(rpr, [_text_el(seg.get("text") or "")]))
        elif typ == "tab":
            p.append(_run_with_rpr(None, [etree.Element(q("tab"))]))
        elif typ == "field":
            fmt = seg.get("format") or {}
            rpr = _build_rpr_el(fmt) if fmt else None
            instr = seg.get("instr") or ""
            cached = seg.get("cached") or ""
            for fld_type in ("begin",):
                p.append(_run_with_rpr(rpr, [_mk("fldChar", fldCharType=fld_type)]))
            it = etree.Element(q("instrText"))
            it.set(XML_SPACE, "preserve")
            it.text = instr if instr.startswith(" ") else " %s " % instr
            p.append(_run_with_rpr(rpr, [it]))
            p.append(_run_with_rpr(rpr, [_mk("fldChar", fldCharType="separate")]))
            p.append(_run_with_rpr(rpr, [_text_el(cached)]))
            p.append(_run_with_rpr(rpr, [_mk("fldChar", fldCharType="end")]))
    return p


def _build_hf_root(kind: str, content: dict):
    root = etree.Element(q("hdr" if kind == "header" else "ftr"),
                         nsmap={"w": W})
    for pspec in content.get("paragraphs") or []:
        root.append(_build_hf_paragraph(pspec))
    if not len(root):
        root.append(etree.Element(q("p")))
    return root


def _new_header_paragraph(text: str):
    """生成一个符合要求的页眉段落：无缩进、居中、带下横线。"""
    from .requirements import _hf_para
    return _hf_para(text=text, align="center", border=True)


def _normalize_header_content(hf_work: dict):
    """统一页眉段落：居中、无首行/左右缩进，并保证有下横线。"""
    for _content in (hf_work.get("headers") or {}).values():
        for _ps in (_content or {}).get("paragraphs") or []:
            _fmt = _ps.setdefault("format", {})
            _fmt["align"] = "center"
            _fmt["first_line_indent_chars"] = 0.0
            _fmt["hanging_indent_chars"] = 0.0
            _fmt["left_indent_chars"] = 0.0
            _fmt.pop("first_line_indent_pt", None)
            _borders = _ps.get("borders")
            if not isinstance(_borders, dict):
                _borders = {}
                _ps["borders"] = _borders
            if not _borders.get("bottom"):
                _borders["bottom"] = {"val": "single", "sz": "6",
                                      "space": "1", "color": "auto"}


def _apply_header_text_override(hf_copy: dict, kind: str, text):
    if text is None:
        return
    content = hf_copy.setdefault(kind + "s", {})
    if not isinstance(content, dict):
        content = {}
        hf_copy[kind + "s"] = content
    target = content.get("odd")
    if target is None and text == "":
        return
    if target is None:
        target = {"paragraphs": []}
        content["odd"] = target
    paras = target.get("paragraphs")
    if not paras:
        paras.append(_new_header_paragraph(text))
        return
    # 找到第一个 text 段，把它替换为给定文字；其它非域文本段留空
    placed = False
    for ps in paras:
        for seg in ps.get("segments") or []:
            if seg.get("type") != "text":
                continue
            if not placed:
                seg["text"] = text
                placed = True
            else:
                seg["text"] = ""
    if not placed:
        first = paras[0]
        first.setdefault("segments", []).insert(
            0, {"type": "text", "text": text, "format": {}})


# ---------------------------------------------------------------- 表格应用

def _table_child_el(tag: str, value):
    """根据 spec 中的属性字典构造 w:tblW / w:jc / w:tblBorders 等。"""
    if value is None:
        return None
    el = etree.Element(q(tag))
    if tag in ("tblBorders", "tblCellMar"):
        for child_name in (_BORDER_CHILDREN if tag == "tblBorders"
                           else _CELLMARGIN_CHILDREN):
            attrs = value.get(child_name)
            if not attrs:
                continue
            ce = etree.Element(q(child_name))
            for k, v in attrs.items():
                ce.set(q(k), str(v))
            el.append(ce)
        if len(el) == 0:
            return None
    else:
        for k, v in value.items():
            el.set(q(k), str(v))
    return el


def _apply_table_format(table, fmt: dict, three_line: bool = False,
                        repeat_header: bool = True):
    tblPr = table.find(q("tblPr"))
    if tblPr is None:
        tblPr = etree.Element(q("tblPr"))
        table.insert(0, tblPr)
    work = dict(fmt or {})
    if three_line:
        work = {
            "tblBorders": {
                "top": {"val": "single", "sz": "12", "space": "0",
                        "color": "auto"},
                "bottom": {"val": "single", "sz": "12", "space": "0",
                           "color": "auto"},
                "left": {"val": "none", "sz": "0", "space": "0",
                         "color": "auto"},
                "right": {"val": "none", "sz": "0", "space": "0",
                          "color": "auto"},
                "insideH": {"val": "none", "sz": "0", "space": "0",
                            "color": "auto"},
                "insideV": {"val": "none", "sz": "0", "space": "0",
                            "color": "auto"},
            },
            "jc": {"val": "center"},
            "tblW": {"w": "0", "type": "auto"},
            "header_repeat": True,
            "header_row_borders": {
                "bottom": {"val": "single", "sz": "6", "space": "0",
                           "color": "auto"}},
        }
    for tag in ("tblW", "jc", "tblInd", "tblLayout", "tblBorders",
                "tblCellMar"):
        if tag in work:
            # 行高/列宽（含表格宽度、固定/自动布局、单元格边距）优先保留目标
            # 文档自己的值。模板往往取多数表的格式（如 autofit），套到大表上
            # 会把原本好看的列宽/行高重算坏（表3.2-15）。
            if tag in ("tblW", "tblInd", "tblLayout", "tblCellMar") \
                    and tblPr.find(q(tag)) is not None:
                continue
            _set_child(tblPr, tag, _table_child_el(tag, work[tag]),
                       _TBLPR_ORDER)
    rows = table.findall(q("tr"))
    if rows and repeat_header:
        # 跨页重复表头：已有 tblHeader 的表保留（模板有 1~2 行表头的情况）；
        # 没有标记的数据表默认把第一行设为标题行。
        _has_header = any(
            r.find(q("trPr")) is not None
            and r.find(q("trPr")).find(q("tblHeader")) is not None
            for r in rows)
        if (not _has_header and len(rows) >= 3
                and len(rows[0].findall(q("tc"))) >= 2):
            trPr = rows[0].find(q("trPr"))
            if trPr is None:
                trPr = etree.Element(q("trPr"))
                rows[0].insert(0, trPr)
            _set_child(trPr, "tblHeader", etree.Element(q("tblHeader")),
                       _TRPR_ORDER)
    if rows and work.get("header_row_borders"):
        for tc in rows[0].findall(q("tc")):
            tcPr = tc.find(q("tcPr"))
            if tcPr is None:
                tcPr = etree.Element(q("tcPr"))
                tc.insert(0, tcPr)
            tcb = tcPr.find(q("tcBorders"))
            if tcb is None:
                tcb = etree.Element(q("tcBorders"))
                # tcBorders must be after tcW/gridSpan/vMerge/tcBorders...
                tcPr.append(tcb)
            for name, attrs in work["header_row_borders"].items():
                for old in tcb.findall(q(name)):
                    tcb.remove(old)
                el = etree.Element(q(name))
                for k, v in attrs.items():
                    el.set(q(k), str(v))
                # schema order top,left,bottom,right,insideH,insideV,tl2br,tr2bl
                order = ("top", "left", "bottom", "right", "insideH",
                         "insideV", "tl2br", "tr2bl")
                idx = len(tcb)
                later = set(order[order.index(name) + 1:]) if name in order else set()
                for i, ch in enumerate(tcb):
                    if ch.tag.split("}")[-1] in later:
                        idx = i
                        break
                tcb.insert(idx, el)


def _ensure_toc_page_break(pkg: DocxPackage, spec: dict, loc: dict) -> int:
    """目录标题另起页：只在还没有分页/分节时补一个 pageBreakBefore。"""
    rules = (spec.get("parts") or {}).get("rules") or {}
    if not rules.get("toc_page_break"):
        return 0
    from . import roles as RR
    from . import writer as WR
    items = RR.iter_all_paragraphs(pkg, loc["nodes"], loc["styles"])
    target = None
    for it in items:
        if it.role == RR.ROLE_TOC_TITLE and (it.text or "").strip():
            target = it.elem
            break
    if target is None:
        return 0
    ppr = target.find(q("pPr"))
    if ppr is not None:
        pb = ppr.find(q("pageBreakBefore"))
        if pb is not None and WR._pbb_effective(pb):
            return 0
    # 前面已是分节/分页，则不重复添加
    probe = WR.prev_block(target)
    while probe is not None and probe.tag == q("p"):
        if WR._has_sectpr(probe):
            return 0
        if any((br.get(q("type")) or "").lower() == "page"
               for br in probe.iter(q("br"))):
            return 0
        ppr_p = probe.find(q("pPr"))
        if ppr_p is not None:
            pb = ppr_p.find(q("pageBreakBefore"))
            if pb is not None and WR._pbb_effective(pb):
                return 0
        if para_text(probe).strip():
            break
        probe = WR.prev_block(probe)
    if ppr is None:
        ppr = etree.Element(q("pPr"))
        target.insert(0, ppr)
    for old in ppr.findall(q("pageBreakBefore")):
        ppr.remove(old)
    el = etree.Element(q("pageBreakBefore"))
    # pStyle 之后插入；其余顺序由 writer 的 pPr 排序保证
    idx = 1 if (ppr.find(q("pStyle")) is not None) else 0
    ppr.insert(idx, el)
    WR._order_ppr(ppr)
    pkg.mark_dirty("word/document.xml")
    return 1


# ---------------------------------------------------------------- 主应用入口

def apply_parts(pkg: DocxPackage, spec: dict, *,
                cover_mode: str = "preserve",
                capture_cover_styles: bool = True,
                apply_page_setup: bool = True,
                apply_header_footer: bool = True,
                header_odd_text: str = None,
                header_even_text: str = None,
                apply_table_format: bool = True,
                table_style: str = "template") -> dict:
    """
    把 spec["parts"] 中的分部格式套用到目标文档。

    cover_mode:
      "preserve" —— 不改封面版式；可把目标封面各段另存为「封面_标题1」等样式
      "template" —— 用模板封面分部的格式重排目标封面（按段落顺序匹配）
    table_style:
      "template" 套用模板表格格式；"three-line" 强制三线表；"keep" 不动
    """
    parts = spec.get("parts") or {}
    stats = {"cover": {}, "page_setup": {}, "header_footer": {},
             "tables": {}, "warnings": []}
    if not parts:
        return stats
    from . import roles as RR
    from . import writer as WR

    styles = StyleTable(pkg.styles_root)
    loc = _locate(pkg, styles)
    blocks = loc["blocks"]

    # ---------- 封面 ----------
    if cover_mode == "preserve" and capture_cover_styles:
        groups = cover_groups(pkg, spec, loc)
        if groups.get("items"):
            root = WR._ensure_styles(pkg)
            name_by_style = {}
            for si, g in enumerate(groups.get("styles") or [], start=1):
                sid = "CF%d" % si
                nm = g.get("style_name") or ("封面_%d" % si)
                # 避免重名
                existing = set()
                for _s in root.findall(q("style")):
                    _n = _s.find(q("name"))
                    if _n is not None and _n.get(q("val")):
                        existing.add(_n.get(q("val")))
                if nm in existing:
                    k = 2
                    while "%s_%d" % (nm, k) in existing:
                        k += 1
                    nm = "%s_%d" % (nm, k)
                WR._upsert_style(root, sid, nm, g.get("format") or {})
                name_by_style[g.get("style_name")] = sid
            pkg.mark_dirty("word/styles.xml")
            applied = 0
            for it in groups.get("items") or []:
                bi = it.get("block")
                if bi is None or bi >= len(blocks):
                    continue
                p = blocks[bi]
                if p.tag != q("p"):
                    continue
                sid = name_by_style.get(it.get("style_name"))
                if not sid:
                    continue
                ppr = p.find(q("pPr"))
                if ppr is None:
                    ppr = etree.Element(q("pPr"))
                    p.insert(0, ppr)
                for old in ppr.findall(q("pStyle")):
                    ppr.remove(old)
                ps = etree.Element(q("pStyle"))
                ps.set(q("val"), sid)
                ppr.insert(0, ps)
                applied += 1
            if applied:
                pkg.mark_dirty("word/document.xml")
            stats["cover"] = {"mode": "preserve", "styles": len(groups.get("styles") or []),
                              "paragraphs": applied}
    elif cover_mode == "template":
        cpart = parts.get("cover") or {}
        t_styles = {g.get("style_name"): g for g in (cpart.get("styles") or [])}
        t_items = cpart.get("items") or []
        if t_items:
            target_items = cover_groups(pkg, spec, loc).get("items") or []
            if len(target_items) != len(t_items):
                stats["warnings"].append(
                    "目标封面段落数与模板封面不一致（%d≠%d），已保留目标封面未重排"
                    % (len(target_items), len(t_items)))
            else:
                root = WR._ensure_styles(pkg)
                # 只需要那些被模板条目引用到的样式
                used = []
                for it in t_items:
                    sn = it.get("style_name")
                    if sn and sn not in used:
                        used.append(sn)
                sid_by_name = {}
                for si, sn in enumerate(used, start=1):
                    g = t_styles.get(sn)
                    if not g:
                        continue
                    sid = "CF%d" % si
                    WR._upsert_style(root, sid, sn, g.get("format") or {})
                    sid_by_name[sn] = sid
                pkg.mark_dirty("word/styles.xml")
                applied = 0
                for item, t_item in zip(target_items, t_items):
                    bi = item.get("block")
                    if bi is None or bi >= len(blocks):
                        continue
                    p = blocks[bi]
                    sid = sid_by_name.get(t_item.get("style_name"))
                    if not sid or p.tag != q("p"):
                        continue
                    g = t_styles.get(t_item.get("style_name")) or {}
                    WR._set_para_style(p, sid, strip=True, spec_dict=g.get("format") or {})
                    applied += 1
                if applied:
                    pkg.mark_dirty("word/document.xml")
                stats["cover"] = {"mode": "template", "paragraphs": applied,
                                  "styles": len(sid_by_name)}
        else:
            stats["warnings"].append("模板中没有识别到封面格式，未套用封面")
    else:
        stats["cover"] = {"mode": cover_mode}

    # ---------- 页面设置 ----------
    page = parts.get("page") or {}
    if apply_page_setup and (page.get("size") or page.get("margins")):
        secs = loc["sections"]
        bi = loc.get("body_section")
        if bi is not None:
            n = 0
            for sec in secs[bi:]:
                sp = sec["sectPr"]
                if page.get("size"):
                    # 不要把所有节都强行改成模板的单页方向：目标文档里
                    # 特意设置的横向节（大图、宽表）必须保留横向。
                    _old_pg = sp.find(q("pgSz"))
                    _old_landscape = False
                    if _old_pg is not None:
                        if (_old_pg.get(q("orient")) or "").lower() == "landscape":
                            _old_landscape = True
                        else:
                            try:
                                _old_landscape = (
                                    int(_old_pg.get(q("w")) or 0)
                                    > int(_old_pg.get(q("h")) or 0))
                            except (TypeError, ValueError):
                                pass
                    if not _old_landscape:
                        _set_sect_prop(sp, "pgSz", _make_pgsz(page["size"]))
                if page.get("margins"):
                    _set_sect_prop(sp, "pgMar", _make_pgmar(page["margins"]))
                n += 1
            pkg.mark_dirty("word/document.xml")
            stats["page_setup"] = {"sections": n}
        else:
            stats["warnings"].append("未找到正文所在节，页面设置未套用")
    if apply_page_setup and page.get("mirror_margins"):
        _set_settings_flag(pkg, "mirrorMargins", True)
    if apply_page_setup and page.get("page_number_format"):
        secs = loc["sections"]
        bi = loc.get("body_section")
        if bi is not None:
            for sec in secs[bi:]:
                sp = sec["sectPr"]
                pgnum = sp.find(q("pgNumType"))
                if pgnum is None:
                    pgnum = etree.Element(q("pgNumType"))
                    _set_sect_prop(sp, "pgNumType", pgnum)
                pgnum.set(q("fmt"), str(page["page_number_format"]))
            pkg.mark_dirty("word/document.xml")

    # ---------- 页眉页脚 ----------
    hf = parts.get("header_footer") or {}
    if apply_header_footer and hf.get("present"):
        hf_work = copy.deepcopy(hf)
        if header_odd_text is not None:
            _apply_header_text_override(hf_work, "header", header_odd_text)
        if header_even_text is not None:
            # 偶数页 header 单独处理
            content = hf_work.setdefault("headers", {})
            tgt = content.get("even")
            if tgt is None:
                tgt = {"paragraphs": []}
                content["even"] = tgt
            paras = tgt.setdefault("paragraphs", [])
            if not paras:
                paras.append(_new_header_paragraph(header_even_text))
            else:
                placed = False
                for ps in paras:
                    for seg in ps.get("segments") or []:
                        if seg.get("type") == "text":
                            if not placed:
                                seg["text"] = header_even_text
                                placed = True
                            else:
                                seg["text"] = ""
                if not placed:
                    paras[0].setdefault("segments", []).insert(
                        0, {"type": "text", "text": header_even_text,
                            "format": {}})
        _hdr_map = hf_work.get("headers") or {}
        if not hf.get("even_and_odd") and "odd" not in _hdr_map and "even" in _hdr_map:
            # 模板不是奇偶页不同，但用户把文字填进了“偶数页页眉文字”时，
            # 把它作为默认（所有页）页眉，避免奇数页没有页眉。
            _hdr_map["odd"] = _hdr_map.pop("even")
        _normalize_header_content(hf_work)
        # 生成页眉/页脚部件
        rid_map = {}
        for kind, key in (("header", "headers"), ("footer", "footers")):
            for k, content in (hf_work.get(key) or {}).items():
                if not content or not (content.get("paragraphs") or []):
                    continue
                root = _build_hf_root(kind, content)
                rid = _register_hf_part(pkg, kind, root)
                rid_map[(kind, k)] = rid
        secs = loc["sections"]
        bi = loc.get("body_section")
        if bi is not None and rid_map:
            # 偶数页设置
            even_on = bool(hf.get("even_and_odd")) or any(
                k == "even" for _, k in rid_map)
            _set_settings_flag(pkg, "evenAndOddHeaders", even_on)
            # 首页不同
            title_page = bool(hf.get("title_page")) or any(
                k == "first" for _, k in rid_map)
            for sec in secs[bi:]:
                sp = sec["sectPr"]
                for tag in ("headerReference", "footerReference"):
                    for old in list(sp.findall(q(tag))):
                        sp.remove(old)
                for (kind, k), rid in rid_map.items():
                    tag = "headerReference" if kind == "header" else "footerReference"
                    typ = {"odd": "default", "even": "even",
                           "first": "first"}[k]
                    _sect_add_ref(sp, kind, typ, rid)
                if title_page:
                    if sp.find(q("titlePg")) is None:
                        _set_sect_prop(sp, "titlePg", etree.Element(q("titlePg")))
                else:
                    for old in list(sp.findall(q("titlePg"))):
                        sp.remove(old)
                # 重新检查 sectPr 子元素顺序的顺序表（引用保持在最前）
            pkg.mark_dirty("word/document.xml")
            stats["header_footer"] = {
                "parts": len(rid_map), "sections": len(secs[bi:]),
                "even_and_odd": even_on, "title_page": title_page,
                "warnings": hf.get("warnings") or [],
            }
        else:
            stats["warnings"].append("未找到正文所在节，页眉页脚未套用")
    elif apply_header_footer and not hf.get("present"):
        stats["header_footer"] = {"parts": 0, "note": "模板未提供页眉页脚"}

    # ---------- 表格格式 ----------
    tfmt = (parts.get("tables") or {}).get("format") or {}
    if apply_table_format and table_style != "keep" and (tfmt or table_style == "three-line"):
        bi = loc.get("body_start") or 0
        n = 0
        for i, b in enumerate(blocks):
            if i < bi or b.tag != q("tbl"):
                continue
            _apply_table_format(b, tfmt, three_line=(table_style == "three-line"))
            n += 1
        if n:
            pkg.mark_dirty("word/document.xml")
        stats["tables"] = {"formatted": n, "style": table_style}
    else:
        stats["tables"] = {"formatted": 0, "style": table_style}

    # ---------- 目录另起页 ----------
    toc_page_breaks = _ensure_toc_page_break(pkg, spec, loc)
    if toc_page_breaks:
        stats["page_breaks"] = toc_page_breaks

    return stats


# ---------------------------------------------------------------- 分部校验

def _hf_text_sig(content: dict) -> list:
    """页眉页脚校验用的文本结构签名：文本 + 域指令（忽略域缓存值）。"""
    out = []
    for ps in content.get("paragraphs") or []:
        bits = []
        for seg in ps.get("segments") or []:
            typ = seg.get("type")
            if typ == "text":
                bits.append(seg.get("text") or "")
            elif typ == "field":
                instr = " ".join((seg.get("instr") or "").split()).upper()
                bits.append("FIELD:" + instr)
            elif typ == "tab":
                bits.append("\t")
        out.append("".join(bits))
    return out


def verify_parts(spec: dict, pkg: DocxPackage, skip=()) -> dict:
    """校验页面设置 / 页眉页脚 / 表格级格式等分部（可按 apply 选项跳过）。"""
    skip = set(skip or ())
    parts = spec.get("parts") or {}
    checks = []
    problems = []
    notes = []
    if not parts:
        return {"checks": checks, "problems": problems, "notes": notes}
    loc = _locate(pkg)
    secs = loc["sections"]
    bi = loc.get("body_section")
    styles = loc["styles"]
    bi_int = bi if isinstance(bi, int) else None
    sp = secs[bi_int]["sectPr"] if bi_int is not None and bi_int < len(secs) else None

    page = parts.get("page") or {}
    if "page_setup" not in skip and sp is not None and (page.get("size") or page.get("margins")):
        issues = []
        for tag, exp, label in (("pgSz", page.get("size"), "纸张"),
                                ("pgMar", page.get("margins"), "页边距")):
            if not exp:
                continue
            el = sp.find(q(tag))
            if el is None:
                issues.append("%s缺失" % label)
                continue
            for k, v in exp.items():
                if str(el.get(q(k))) != str(v):
                    issues.append("%s.%s=%s（期望 %s）" % (
                        label, k, el.get(q(k)), v))
        checks.append({"name": "页面设置", "ok": not issues,
                       "detail": "、".join(issues) if issues else "纸张/页边距与模板一致"})
        if issues:
            problems.append("分部校验：页面设置不一致：%s" % "、".join(issues[:6]))

    hf = parts.get("header_footer") or {}
    if ("header_footer" not in skip and hf.get("present")
            and sp is not None):
        issues = []
        if bool(hf.get("even_and_odd")) != _settings_flag(pkg, "evenAndOddHeaders"):
            issues.append("奇偶页不同设置与规范不一致")
        if bool(hf.get("title_page")) != _sect_flag(sp, "titlePg"):
            issues.append("首页不同的设置与规范不一致")
        rels = _rels(pkg, "word/_rels/document.xml.rels")
        for kind_tag, out_key, label in (
                ("headerReference", "headers", "页眉"),
                ("footerReference", "footers", "页脚")):
            for key, typ, page_label in (("odd", "default", "奇数页"),
                                         ("even", "even", "偶数页"),
                                         ("first", "first", "首页")):
                exp = (hf.get(out_key) or {}).get(key)
                if not exp:
                    continue
                part, _rid = _resolve_hf_part(pkg, secs, bi_int, kind_tag, typ, rels)
                if not part:
                    issues.append("%s%s缺失" % (page_label, label))
                    continue
                actual = _extract_hf_part(pkg, styles, part)
                if _hf_text_sig(exp) != _hf_text_sig(actual):
                    issues.append("%s%s内容与规范不一致" % (page_label, label))
        checks.append({"name": "页眉页脚", "ok": not issues,
                       "detail": "、".join(issues) if issues else "页眉页脚内容与规范一致"})
        if issues:
            problems.append("分部校验：页眉页脚不一致：%s" % "、".join(issues[:6]))

    tf = (parts.get("tables") or {}).get("format") or {}
    if ("tables" not in skip and tf.get("tblBorders")):
        body_start = loc.get("body_start") or 0
        tabs = [b for i, b in enumerate(loc["blocks"])
                if i >= body_start and b.tag == q("tbl")]
        if not tabs:
            notes.append("分部校验：目标文档没有表格，跳过表格格式比对")
        else:
            exp_b = tf.get("tblBorders")
            bad = 0
            for t in tabs:
                af = _extract_table_format(t, pkg, styles) or {}
                if af.get("tblBorders") != exp_b:
                    bad += 1
            checks.append({
                "name": "表格格式", "ok": bad == 0,
                "detail": ("%d/%d 个表格边框与模板不一致" % (bad, len(tabs)))
                if bad else "%d 个表格边框与模板一致" % len(tabs)})
            if bad:
                problems.append("分部校验：%d/%d 个表格边框与模板不一致"
                                % (bad, len(tabs)))
    return {"checks": checks, "problems": problems, "notes": notes}
