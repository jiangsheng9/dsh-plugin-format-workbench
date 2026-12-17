# -*- coding: utf-8 -*-
"""
技术报告排版补充要求（用户 2026-12-17 整理稿）。

重要定位：
  * 这是 **补充/兜底**，不是最终规范。模板（范本）里识别出的格式永远优先；
  * 只有模板没有识别到某个角色、某个分部、或页眉页脚/目录分级等格式时，
    才用这里的默认值补齐，并在 spec["supplement"] / warnings 中明确标注；
  * 用户可以从界面继续修改这些默认值，后续可替换成正式版要求。

来源要点：封面/目录/图清单/表清单/正文/附件/附录分部；页眉页脚与页码；
页面设置（A4/A3、3cm 边距等）；中文封面；目录分级；标题/正文/题注/公式字号；
表格三线表建议；图/表/公式的位置与编号要求。
"""
from __future__ import annotations

import copy
import re

HOST_ROLE_KEYS = (
    "role", "n", "cn_font", "en_font", "size_pt", "size_cn", "bold",
    "italic", "align", "line_rule", "line_value", "space_before_pt",
    "space_after_pt", "space_before_lines", "space_after_lines",
    "first_line_indent_chars", "first_line_indent_pt",
    "hanging_indent_chars", "left_indent_chars", "outline_level",
    "style_name",
)

BASE_ROLE_FMT = {
    "cn_font": None, "en_font": "Times New Roman", "size_pt": None,
    "bold": False, "italic": False, "align": "both",
    "line_rule": "auto", "line_value": 1.0,
    "space_before_pt": 0.0, "space_after_pt": 0.0,
    "space_before_lines": None, "space_after_lines": None,
    "first_line_indent_chars": 0.0, "first_line_indent_pt": None,
    "hanging_indent_chars": 0.0, "left_indent_chars": 0.0,
    "outline_level": None, "style_name": "",
}

# 只收录整理稿里明确给出了排版要求的角色。
ROLE_SUPPLEMENTS = {
    "一级标题": {
        "cn_font": "黑体", "size_pt": 16.0, "bold": True, "align": "center",
        "line_rule": "auto", "line_value": 1.0,
        "space_before_lines": 2.0, "space_after_lines": 2.0,
        "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "left_indent_chars": 0.0,
    },
    "二级标题": {
        "cn_font": "黑体", "size_pt": 14.0, "bold": True, "align": "center",
        "line_rule": "auto", "line_value": 1.0,
        "space_before_lines": 1.0, "space_after_lines": 1.0,
        "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "left_indent_chars": 0.0,
    },
    "三级标题": {
        "cn_font": "黑体", "size_pt": 12.0, "bold": False, "align": "left",
        "line_rule": "auto", "line_value": 1.0,
        "space_before_lines": 1.0, "space_after_lines": 1.0,
        "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "left_indent_chars": 0.0,
    },
    "正文": {
        "cn_font": "宋体", "en_font": "Times New Roman", "size_pt": 12.0,
        "bold": False, "align": "both", "line_rule": "exact",
        "line_value": 20.0, "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 2.0, "hanging_indent_chars": 0.0,
        "left_indent_chars": 0.0,
    },
    "图题注": {
        "cn_font": "宋体", "en_font": "Times New Roman", "size_pt": 10.5,
        "bold": False, "align": "center", "line_rule": "auto",
        "line_value": 1.0, "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "hanging_indent_chars": 0.0,
        "left_indent_chars": 0.0,
    },
    "照片题注": {
        "cn_font": "宋体", "en_font": "Times New Roman", "size_pt": 10.5,
        "bold": False, "align": "center", "line_rule": "auto",
        "line_value": 1.0, "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "hanging_indent_chars": 0.0,
        "left_indent_chars": 0.0,
    },
    "表题注": {
        "cn_font": "宋体", "en_font": "Times New Roman", "size_pt": 10.5,
        "bold": False, "align": "center", "line_rule": "auto",
        "line_value": 1.0, "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "hanging_indent_chars": 0.0,
        "left_indent_chars": 0.0,
    },
    "目录标题": {
        "cn_font": "黑体", "en_font": "Times New Roman", "size_pt": 16.0,
        "bold": True, "align": "center", "line_rule": "auto",
        "line_value": 1.0, "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0,
    },
    "目录条目": {
        "cn_font": "宋体", "en_font": "Times New Roman", "size_pt": 14.0,
        "bold": False, "align": "both", "line_rule": "exact",
        "line_value": 20.0, "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "left_indent_chars": 0.0,
    },
    "公式": {
        # 整理稿只明确了公式编号为 Times New Roman 10.5 磅、右对齐；公式本体的
        # 对齐/缩进通常依赖模板里的制表位，故这里只补字符级格式与基本段落属性。
        "cn_font": "宋体", "en_font": "Times New Roman", "size_pt": 10.5,
        "bold": False, "align": "left", "line_rule": "auto",
        "line_value": 1.0, "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "left_indent_chars": 0.0,
    },
}

TOC_LEVEL_SUPPLEMENTS = {
    "1": {
        "cn_font": "宋体", "en_font": "Times New Roman", "size_pt": 14.0,
        "bold": False, "align": "both", "line_rule": "exact",
        "line_value": 20.0, "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "left_indent_chars": 0.0,
    },
    "2": {
        "cn_font": "宋体", "en_font": "Times New Roman", "size_pt": 12.0,
        "bold": False, "align": "both", "line_rule": "exact",
        "line_value": 20.0, "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "left_indent_chars": 1.0,
    },
    "3": {
        "cn_font": "宋体", "en_font": "Times New Roman", "size_pt": 12.0,
        "bold": False, "align": "both", "line_rule": "exact",
        "line_value": 20.0, "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "left_indent_chars": 2.0,
    },
}

# 目录/清单“标题…………页码”的右对齐点前导制表位（A4、3cm 边距时文本宽度约 8504 twips）。
# 模板或目标文档已有制表位时以它们为准；只有完全缺失时用它补。
TOC_TAB_STOPS = [{"val": "right", "leader": "dot", "pos": "8504"}]

PAGE_SUPPLEMENT = {
    "size": {"w": "11906", "h": "16838"},          # A4 纵向
    "margins": {"top": "1701", "right": "1701", "bottom": "1701",
                "left": "1701", "header": "1417", "footer": "1134",
                "gutter": "0"},
    "page_number_format": "decimal",
    "title_page": False,
    "even_and_odd": True,
    "mirror_margins": False,
}

RULES_SUPPLEMENT = {
    "cover_preserve": True,
    "toc_page_break": True,
    "body_chapter_page_break": True,
    "attachments_page_break": True,
    "figure_lists_optional": True,
    "table_lists_optional": True,
    "table_three_line_suggested": True,
    "header_footer_from_chapter_one": True,
    "page_number_from_body": True,
    "figure_caption_below": True,
    "table_caption_above": True,
    "formula_number_right_parentheses": True,
}

SUPPLEMENT_META = {
    "source": "排版要求整理.docx",
    "status": "supplement",
    "version": "2026-12-17",
    "note": "整理稿不完整，仅作为模板缺失时的补充默认；模板中实际识别到的格式优先。",
}


def _finalize_role(role: str, over: dict) -> dict:
    d = dict(BASE_ROLE_FMT)
    d.update(over or {})
    d["role"] = role
    d["n"] = 0
    d["coverage"] = {}
    d["examples"] = []
    d["source"] = "supplement"
    try:
        from .profile import _to_parafmt, pt_to_cn_name
        d["size_cn"] = pt_to_cn_name(d.get("size_pt")) if d.get("size_pt") else ""
        d["describe"] = _to_parafmt(d).describe()
    except Exception:
        d["size_cn"] = ""
        d["describe"] = ""
    return d


def _run_fmt(size=10.5, cn="宋体", en="Times New Roman"):
    return {"cn_font": cn, "en_font": en, "size_pt": size,
            "bold": False, "italic": False, "underline": False}


def _hf_para(text=None, align="center", border=False, field=False,
             size=10.5):
    fmt = {
        "align": align, "line_rule": "auto", "line_value": 1.0,
        "space_before_pt": 0.0, "space_after_pt": 0.0,
        "first_line_indent_chars": 0.0, "left_indent_chars": 0.0,
    }
    borders = {}
    if border:
        borders = {"bottom": {"val": "single", "sz": "6",
                              "space": "1", "color": "auto"}}
    segments = []
    if field:
        segments.append({"type": "field", "instr": " PAGE \\* MERGEFORMAT ",
                         "cached": "1",
                         "format": _run_fmt(size=size)})
    if text:
        segments.append({"type": "text", "text": text,
                         "format": _run_fmt(size=size)})
    return {"format": fmt, "tabs": [], "borders": borders,
            "segments": segments}


def _guess_header_texts(spec: dict):
    """从封面内容里给出页眉文字的启发式建议（无法确定时用占位）。"""
    items = ((spec.get("parts") or {}).get("cover") or {}).get("items") or []
    title = ""
    for it in items:
        sn = it.get("style_name") or ""
        if "标题" in sn and "副" not in sn and it.get("text"):
            title = it["text"].strip()
            break
    if not title:
        ex = ((spec.get("roles") or {}).get("封面标题") or {}).get("examples") or []
        if ex:
            title = ex[0]
    company = ""
    pat = re.compile(r"公司|集团|研究院|勘察院|设计院|地质院|研究所|中心")
    cands = [it.get("text", "").strip() for it in items
             if it.get("text") and 2 <= len(it.get("text", "").strip()) <= 40
             and pat.search(it.get("text", ""))]
    if cands:
        cands.sort(key=len)
        company = cands[0]
    return company or "XX公司", title.strip() or "XX报告"


def _default_header_footer(spec: dict) -> dict:
    odd_text, even_text = _guess_header_texts(spec)
    hf = {
        "present": True,
        "headers": {
            "odd": {"paragraphs": [_hf_para(text=odd_text, align="center",
                                            border=True)]},
            "even": {"paragraphs": [_hf_para(text=even_text, align="center",
                                             border=True)]},
        },
        "footers": {
            "odd": {"paragraphs": [_hf_para(align="right", field=True)]},
            "even": {"paragraphs": [_hf_para(align="left", field=True)]},
        },
        "even_and_odd": True,
        "title_page": False,
        "source": "supplement",
        "suggested_texts": {"odd": odd_text, "even": even_text},
        "warnings": [
            "模板没有页眉页脚，按补充要求生成默认：页眉居中宋体五号+下划线，"
            "页码在外侧（奇数页右、偶数页左）；页眉文字按封面推断为"
            "「%s」/「%s」，可在选项里修改" % (odd_text, even_text)
        ],
    }
    return hf


def apply_supplements(spec: dict) -> dict:
    """模板没有的格式才用补充要求补齐，并把补齐项逐条标记。"""
    roles = spec.setdefault("roles", {})
    added_roles = []
    for role, over in ROLE_SUPPLEMENTS.items():
        if role not in roles:
            roles[role] = _finalize_role(role, over)
            added_roles.append(role)

    parts = spec.setdefault("parts", {})
    toc = parts.setdefault("toc", {"present": False, "entry_count": 0,
                                   "levels": {}})
    levels = toc.setdefault("levels", {})
    added_levels = []
    for lvl, over in TOC_LEVEL_SUPPLEMENTS.items():
        if lvl not in levels:
            ds = _finalize_role("目录条目", over)
            ds["level"] = int(lvl)
            levels[lvl] = ds
            added_levels.append(lvl)
    tabs_added = []
    for lvl, ds in levels.items():
        if not ds.get("tabs"):
            ds["tabs"] = copy.deepcopy(TOC_TAB_STOPS)
            tabs_added.append(str(lvl))
    generic_toc = roles.get("目录条目")
    if isinstance(generic_toc, dict) and not generic_toc.get("tabs"):
        generic_toc["tabs"] = copy.deepcopy(TOC_TAB_STOPS)
    list_tabs_added = []
    for _role in ("图清单条目", "表清单条目"):
        _d = roles.get(_role)
        if isinstance(_d, dict) and not _d.get("tabs"):
            _d["tabs"] = copy.deepcopy(TOC_TAB_STOPS)
            list_tabs_added.append(_role)

    page = parts.setdefault("page", {})
    page_added = False
    if not page.get("size"):
        page["size"] = copy.deepcopy(PAGE_SUPPLEMENT["size"])
        page_added = True
    if not page.get("margins"):
        page["margins"] = copy.deepcopy(PAGE_SUPPLEMENT["margins"])
        page_added = True
    for k in ("page_number_format", "title_page", "even_and_odd",
              "mirror_margins"):
        if k not in page:
            page[k] = copy.deepcopy(PAGE_SUPPLEMENT[k])
            page_added = True
    if page_added and page.get("source") in (None, ""):
        page["source"] = "supplement+template"

    notes = []
    hf = parts.get("header_footer") or {}
    hf_added = False
    if not hf.get("present"):
        parts["header_footer"] = _default_header_footer(spec)
        hf_added = True
    elif not hf.get("headers"):
        # 模板可能只有页脚（真实模板常见），但页眉仍是统一要求：
        # 居中、无缩进、带下横线。缺少时按补充要求生成，不覆盖已有页脚。
        _odd_text, _even_text = _guess_header_texts(spec)
        if hf.get("even_and_odd"):
            hf["headers"] = {"odd": {"paragraphs": [
                _hf_para(text=_odd_text, align="center", border=True)]}}
            hf["headers"]["even"] = {"paragraphs": [
                _hf_para(text=_even_text, align="center", border=True)]}
            hf["suggested_texts"] = {"odd": _odd_text, "even": _even_text}
        else:
            # 不是奇偶页不同：默认用报告名作全篇页眉（不能把公司名当报告页眉）。
            hf["headers"] = {"odd": {"paragraphs": [
                _hf_para(text=_even_text, align="center", border=True)]}}
            hf["suggested_texts"] = {"odd": _even_text, "even": ""}
        notes.append("模板缺少页眉，已按补充要求生成默认页眉（居中、无缩进、带下横线）")
    parts.setdefault("rules", {}).update(RULES_SUPPLEMENT)

    (parts.get("tables") or {}).setdefault("three_line_suggested", True)

    if added_roles:
        notes.append("模板缺少以下角色，已用补充要求默认补齐：%s"
                     % "、".join(added_roles))
    if added_levels:
        notes.append("目录缺少分级格式，已用补充要求补齐层级：%s"
                     % "、".join(added_levels))
    if tabs_added:
        notes.append("目录以下层级缺少页码右对齐制表位，已用补充要求补齐：%s"
                     % "、".join(tabs_added))
    if list_tabs_added:
        notes.append("图表清单条目缺少页码右对齐制表位，已用补充要求补齐：%s"
                     % "、".join(list_tabs_added))
    if page_added:
        notes.append("页面设置/页码格式有缺失字段，已用补充要求补齐")
    if hf_added:
        notes.append("模板无页眉页脚，已按补充要求生成默认页眉页脚")
    spec["supplement"] = dict(SUPPLEMENT_META)
    spec["supplement"]["applied"] = notes
    if notes:
        spec.setdefault("warnings", []).append(
            "已启用补充要求（模板格式优先）：" + "；".join(notes))
    return spec
