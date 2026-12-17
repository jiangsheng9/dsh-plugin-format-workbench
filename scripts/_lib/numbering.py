# -*- coding: utf-8 -*-
"""
report-format —— 从模板识别“编号方案”。

两类方案：
  1) 标题编号方案：如模板用「第一章 / 第一节 / 一、 / （1）」还是
     「第一章 / 1.1 / 1.1.1」；套用时用同一套多级列表与清除规则。
  2) 题注编号方案：如模板图题注是「图2.1-1」（按二级标题编号 2.1 + 序号）
     还是「图3-1」（按章编号 + 序号）或「图3.1.1」（二级标题编号 3.1
     + 用 . 连接序号）。

模板样式优先：识别不出来时套用方使用默认方案（第一章 / 1.1 / ...，
图1-1）。
"""
from __future__ import annotations

import re
from collections import Counter

from . import roles as R

_CN_NUM = "一二三四五六七八九十百零〇"

# 标题编号模式：group(1)=完整编号前缀，group(2)=其中的数字（中文或阿拉伯）
HEADING_PATTERNS = [
    dict(key="chapter_zh", re=re.compile(r"^\s*(第\s*([%s\d]+)\s*章)[\s、.．:：]*" % _CN_NUM)),
    dict(key="section_zh", re=re.compile(r"^\s*(第\s*([%s\d]+)\s*节)[\s、.．:：]*" % _CN_NUM)),
    dict(key="part_zh", re=re.compile(r"^\s*(第\s*([%s\d]+)\s*(?:部分|篇))[\s、.．:：]*" % _CN_NUM)),
    dict(key="cn_ord", re=re.compile(r"^\s*(([%s]+)\s*[、.．])[\s]*" % _CN_NUM)),
    dict(key="cn_paren", re=re.compile(r"^\s*([（(]\s*([%s]+)\s*[)）])[\s]*" % _CN_NUM)),
    dict(key="paren_num", re=re.compile(r"^\s*([（(]\s*([0-9０-９]+)\s*[)）])[\s]*")),
    dict(key="dotted", re=re.compile(
        r"^\s*(([0-9０-９]+(?:\s*[.．]\s*[0-9０-９]+)+))[\s、.．:：]*")),
    dict(key="num_dot", re=re.compile(r"^\s*(([0-9０-９]+)\s*[.．])[\s]*")),
    dict(key="num_ideographic", re=re.compile(r"^\s*(([0-9０-９]+)\s*、)[\s]*")),
]


def _has_cn(s: str) -> bool:
    return bool(re.search(r"[%s]" % _CN_NUM, s or ""))


def _lvl_text(pat: dict, m, level: int) -> tuple:
    """由模板文本和匹配结果生成 lvlText 与 isLgl。"""
    full = m.group(1)
    if pat["key"] == "dotted":
        raw = m.group(2)
        comps = re.findall(r"[0-9０-９]+", raw)
        lvl = ".".join("%%%d" % (i + 1) for i in range(len(comps)))
        return lvl, True
    start2 = m.start(2) - m.start(1)
    end2 = m.end(2) - m.start(1)
    return (full[:start2] + ("%%%d" % level) + full[end2:], False)


def _suff_of(text: str, m) -> str:
    rest = text[m.end(1):]
    if rest[:1] == "\t":
        return "tab"
    if rest[:1] and rest[:1].isspace():
        return "space"
    return "nothing"


def _is_numbered_heading(text: str) -> bool:
    t = (text or "").strip()
    return any(p["re"].match(t) for p in HEADING_PATTERNS)


def heading_pattern_key(text: str):
    t = (text or "").strip()
    for p in HEADING_PATTERNS:
        if p["re"].match(t):
            return p["key"]
    return None


def heading_allowed(level: int, text: str, scheme: dict):
    """模板编号方案是否允许该文本作为第 level 级标题。

    返回 None 表示文本没有可识别的手打编号（不据此降级）；False 表示
    它的编号形态不符合模板该级样式（如模板三级是「一、」「1.」，而正文
    的「5、侏罗系（J）」是列表项）。
    """
    key = heading_pattern_key(text)
    if key is None or not scheme:
        return None
    allowed = ((scheme.get("levels") or {}).get(str(level)) or {}).get("allowed") or []
    if not allowed:
        return None
    return key in allowed


def detect_heading_numbering(items: list) -> dict:
    """
    从模板的标题段落识别各级编号格式。
    返回 {"source":"template","levels":{"1":{...},...},"confidence":...}
    """
    by_role = {}
    for it in items:
        if it.in_table:
            continue
        if it.role in (R.ROLE_HEADING1, R.ROLE_HEADING2,
                       R.ROLE_HEADING3, R.ROLE_HEADING4):
            txt = (it.text or "").strip()
            if txt:
                _b = by_role.setdefault(it.role, {"all": [], "styled": []})
                _b["all"].append(txt)
                _sn = (it.style_name or "").strip().lower()
                if (("heading" in _sn and any(c.isdigit() for c in _sn))
                        or "标题" in (it.style_name or "")
                        or _sn.startswith("rf_")):
                    _b["styled"].append(txt)
    role_level = {R.ROLE_HEADING1: 1, R.ROLE_HEADING2: 2,
                  R.ROLE_HEADING3: 3, R.ROLE_HEADING4: 4}
    levels = {}
    examples = []
    confs = []
    for role, _buckets in by_role.items():
        # 模板实际使用的 Heading 样式才是“标题”的语义来源；无样式的
        # 「1、震旦系」等短段落只是正文列表，不能拿来决定标题编号方案。
        texts = _buckets["styled"] or _buckets["all"]
        lvl = role_level[role]
        matches_by_pat = {}
        for pat in HEADING_PATTERNS:
            matched = []
            for t in texts:
                m = pat["re"].match(t)
                if m:
                    matched.append((t, m))
            if matched:
                matches_by_pat[pat["key"]] = (pat, matched)
        # 模板的“风格”以该级第一次出现的编号样式为准（例如某些模板的
        # Heading 3 既出现「一、」又出现「1.」，用户指定三级标题按「一、」）。
        chosen = None
        for t in texts:
            for pat in HEADING_PATTERNS:
                m = pat["re"].match(t)
                if m and pat["key"] in matches_by_pat:
                    chosen = (pat, matches_by_pat[pat["key"]][1])
                    break
            if chosen:
                break
        if not chosen:
            continue
        pat, matched = chosen
        count = len(matched)
        # 取最常见的后缀/字符格式
        fmts = Counter("cn" if _has_cn(m.group(2)) else "decimal"
                       for _, m in matched)
        num_fmt = "chineseCounting" if fmts["cn"] >= fmts["decimal"] else "decimal"
        # 用第一个匹配生成 lvlText 模板（中文/阿拉伯数字都占位）
        lvl_text, is_lgl = _lvl_text(pat, matched[0][1], lvl)
        suffs = Counter(_suff_of(t, m) for t, m in matched)
        suff = suffs.most_common(1)[0][0]
        allowed = [p["key"] for p in HEADING_PATTERNS
                   if p["key"] in matches_by_pat
                   and (len(matches_by_pat[p["key"]][1]) >= 2
                        or len(matches_by_pat[p["key"]][1]) / float(len(texts)) >= 0.05)]
        if pat["key"] not in allowed:
            allowed.append(pat["key"])
        allowed = [p["key"] for p in HEADING_PATTERNS if p["key"] in allowed]
        levels[str(lvl)] = {
            "numFmt": num_fmt,
            "lvlText": lvl_text,
            "isLgl": bool(is_lgl),
            "suff": suff,
            "strip": pat["re"].pattern,
            "strips": [p["re"].pattern for p in HEADING_PATTERNS
                       if p["key"] in allowed],
            "allowed": allowed,
            "pattern": pat["key"],
            "matched": count,
            "total": len(texts),
            "confidence": round(count / float(len(texts)), 3),
            "examples": [t[:40] for t, _ in matched[:3]],
        }
        confs.append(count / float(len(texts)))
        if len(examples) < 5:
            examples.append(matched[0][0][:40])
    if not levels:
        return {}
    return {
        "source": "template",
        "levels": levels,
        "confidence": round(sum(confs) / len(confs), 3),
        "examples": examples,
    }


def detect_caption_numbering(items: list) -> dict:
    """
    从模板题注识别题注编号方案：
      * level: 题注前缀使用几级标题编号（1=章，2=章.节，3=章.节.小节…）
      * sep: 标题编号与题注序号之间的分隔符（- 或 .）
      * reset_level: SEQ 的 \\s 重置层级（默认等于 level）
    """
    from .autonum import RE_CAPTION
    counts = [0, 0, 0, 0]
    scores = Counter()
    examples = {}
    total = 0
    part_aware = False
    for it in items:
        role = it.role
        if role == R.ROLE_HEADING1:
            if R.is_part_heading(it.text or ""):
                part_aware = True
                continue
            if not _is_numbered_heading(it.text or ""):
                continue
            counts = [counts[0] + 1, 0, 0, 0]
        elif role == R.ROLE_HEADING2:
            if not _is_numbered_heading(it.text or ""):
                continue
            counts[1] += 1
            counts[2] = counts[3] = 0
        elif role == R.ROLE_HEADING3:
            if not _is_numbered_heading(it.text or ""):
                continue
            counts[2] += 1
            counts[3] = 0
        elif role == R.ROLE_HEADING4:
            if not _is_numbered_heading(it.text or ""):
                continue
            counts[3] += 1
        elif role in (R.ROLE_FIG_CAPTION, R.ROLE_TAB_CAPTION,
                      R.ROLE_PHOTO_CAPTION):
            txt = (it.text or "").strip()
            m = RE_CAPTION.match(txt)
            if not m:
                continue
            total += 1
            raw = re.sub(r"\s+", "", m.group(2))
            raw = raw.replace("．", ".").replace("－", "-")
            for L in range(1, 5):
                if any(c == 0 for c in counts[:L]):
                    continue
                prefix = ".".join(str(c) for c in counts[:L])
                if not raw.startswith(prefix):
                    continue
                rest = raw[len(prefix):]
                if len(rest) >= 2 and rest[0] in ".-" and rest[1:].isdigit():
                    key = (L, rest[0])
                    scores[key] += 1
                    examples.setdefault(key, []).append(txt[:60])
    if part_aware or not scores or total == 0:
        return {}
    (L, sep), n = scores.most_common(1)[0]
    return {
        "source": "template",
        "level": L,
        "sep": sep,
        "reset_level": L,
        "path_sep": ".",
        "matched": n,
        "total": total,
        "confidence": round(n / float(total), 3),
        "examples": examples.get((L, sep), [])[:4],
    }


def caption_prefix_fields(level: int, heading_numbering: dict,
                          style_names: dict):
    """
    生成题注前缀的 STYLEREF 组成。

    返回 [{"style":..., "kind":"path"|"bare", "upto":n}, ...]；
    多个 segment 之间用 "." 连接。若某一级标题样式编号本身已包含上级
    （lvlText 含 %1..%k），该级 STYLEREF 视为完整路径，替换之前的 segment；
    否则视为只取本级编号，追加到列表。
    """
    if not heading_numbering or not style_names:
        return None
    levels = heading_numbering.get("levels") or {}
    segs = []
    for k in range(1, level + 1):
        d = levels.get(str(k))
        style = style_names.get(str(k))
        if not d or not style:
            return None
        lvltext = d.get("lvlText") or ""
        path = all(("%%%d" % j) in lvltext for j in range(1, k + 1))
        if path:
            segs = [{"style": style, "kind": "path", "upto": k}]
        else:
            segs.append({"style": style, "kind": "bare", "upto": k})
    return segs or None
