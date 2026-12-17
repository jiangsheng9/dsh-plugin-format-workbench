# -*- coding: utf-8 -*-
"""
report-format —— 角色格式画像（本 skill 的核心新增能力）。

它回答的问题
------------
给一份**已经排好版的文档**（不是模板、没有规范样式表），
"它的正文是什么格式？一级标题是什么格式？题注是什么格式？表格内容是什么格式？"

做法
----
    1) 用 roles.collect_role_items 把每个段落归入结构角色；
    2) 取每个段落的**实际生效格式**（effective_fmt：docDefaults + 样式链 + 直接格式）；
    3) 对每个角色、每个格式维度取**众数** —— 而不是平均值。
       理由：格式是离散的规范值，平均值会造出"13.7 磅"这种没人用过的字号。
    4) 同时给出**覆盖率**（该维度被显式声明的段落比例）与**一致性**，
       这两个数字是"这份规范可不可信"的证据，必须如实报出。

两条容易踩的坑（已在实现里处理）
--------------------------------
  * `firstLineChars`（字符）与 `firstLine`（磅）同时存在时，**字符值覆盖磅值**，
    不是相加。见 ooxml._merge_fmt 的注释与 [MS-OI29500] 2.1.44。
  * 行距的"倍数"与"固定值"必须**成对统计**，否则会配出
    "固定值 1.5 磅"这种荒谬组合。
"""
from __future__ import annotations

import datetime
import os
import re
from collections import Counter
from typing import Optional

from .ooxml import (DocxPackage, StyleTable, ParaFmt, q, effective_fmt,
                    parse_ppr, pt_to_cn_name, CN_FONT_SIZE, effective_fmt as _eff)
from . import roles as R

SCHEMA_VERSION = 1

# ---- 合理性上限：超过即判定为"源文档脏数据"，不是排版意图 ----
# 实测案例：某转换稿的一级标题写着 firstLineChars="20000"、firstLine="48000"，
# 即"首行缩进 200 字符 / 2400 磅"—— 明显是生成器的单位错误（本意 2 字符 = 24 磅，
# 整整放大了 100 倍）。忠实照搬会把目标文档缩进到半页之外，所以必须拦。
# 处理原则：**默认归整，但每一处都如实报出**（不静默、也不放任）。
PLAUSIBLE = {
    "first_line_indent_chars": 8.0,     # 首行缩进超过 8 字符不可能是排版意图
    "hanging_indent_chars": 8.0,
    "left_indent_chars": 20.0,
    "first_line_indent_pt": 96.0,       # 96 磅 ≈ 小四的 8 字符
    "space_before_pt": 120.0,
    "space_after_pt": 120.0,
}
LINE_PT_CAP = 200.0
LINE_AUTO_CAP = 5.0
SIZE_CAP = 72.0


def _clamp_role(role: str, d: dict, adjustments: list, clamp: bool = True) -> None:
    """把不合理的格式值归整掉，并**逐条记录**（原值 → 新值）。"""
    for key, cap in PLAUSIBLE.items():
        v = d.get(key)
        if v is None or abs(v) <= cap:
            continue
        rec = {"role": role, "key": key, "from": v,
               "reason": "超出合理上限 %g" % cap}
        if clamp:
            d[key] = 0.0
            rec["to"] = 0.0
        adjustments.append(rec)

    rule, val = d.get("line_rule"), d.get("line_value")
    if val is not None:
        cap = LINE_AUTO_CAP if rule == "auto" else LINE_PT_CAP
        if val > cap:
            rec = {"role": role, "key": "line_value", "from": val,
                   "reason": "行距超出合理上限 %g" % cap}
            if clamp:
                d["line_value"] = None       # 交回"未声明"，由目标文档继承
                rec["to"] = None
            adjustments.append(rec)

    if d.get("size_pt") and d["size_pt"] > SIZE_CAP:
        rec = {"role": role, "key": "size_pt", "from": d["size_pt"],
               "reason": "字号超出合理上限 %g" % SIZE_CAP}
        adjustments.append(rec)


# ---- Word 内置默认值（某维度全篇都没显式声明时用它兜底，并标 defaulted）----
WORD_DEFAULTS = {
    "align": "left",
    "line_rule": "auto",
    "line_value": 1.0,
    "space_before_pt": 0.0,
    "space_after_pt": 0.0,
    "first_line_indent_chars": 0.0,
    "hanging_indent_chars": 0.0,
    "left_indent_chars": 0.0,
    "bold": False,
    "italic": False,
}

# 需要画像的段落级维度
PARA_PROPS = ("align", "space_before_pt", "space_after_pt",
              "space_before_lines", "space_after_lines",
              "first_line_indent_chars", "first_line_indent_pt",
              "hanging_indent_chars", "left_indent_chars", "outline_level")
# 需要画像的字符级维度
RUN_PROPS = ("cn_font", "en_font", "size_pt", "bold", "italic")

# 行距档位（--snap 时吸附用）
LINE_TIERS = (1.0, 1.15, 1.25, 1.5, 1.75, 2.0, 2.5, 3.0)
SIZE_TIERS = sorted(CN_FONT_SIZE.values())

# 集团《技术报告模板》的角色样式名（--kind template 的默认映射）
DEFAULT_TEMPLATE_MAP = {
    R.ROLE_COVER_TITLE: "BZ_封面_名称",
    R.ROLE_COVER_SUB:   "BZ_封面_名称",
    R.ROLE_HEADING1:    "heading 1",
    R.ROLE_HEADING2:    "BZ_二级标题",
    R.ROLE_HEADING3:    "GIS三级标题",
    R.ROLE_HEADING4:    "GIS三级标题",
    R.ROLE_BODY:        "GIS正文",
    R.ROLE_LIST_ITEM:   "GIS正文",
    R.ROLE_FIG_CAPTION: "caption",
    R.ROLE_TAB_CAPTION: "caption",
    R.ROLE_TOC_TITLE:   "BZ_目录_标题",
    R.ROLE_TOC_ENTRY:   "toc 1",
    R.ROLE_TABLE_TEXT:  "GIS表中文字",
}


# ---------------------------------------------------------------- 统计工具

def _key(v):
    """把值变成可哈希的键（浮点先定精度，避免 12.0000001 分裂成两档）。"""
    if isinstance(v, float):
        return round(v, 2)
    return v


def _mode(values: list) -> tuple:
    """
    在**非 None 值**里取众数。

    返回 (value, ratio, n_declared, n_total)
      ratio = 众数出现次数 / 非 None 值个数（该维度内部的一致性）
    """
    total = len(values)
    vals = [v for v in values if v is not None]
    if not vals:
        return None, 0.0, 0, total
    c = Counter(_key(v) for v in vals)
    val, n = c.most_common(1)[0]
    return val, n / len(vals), len(vals), total


def _snap_size(pt: Optional[float]) -> Optional[float]:
    if pt is None:
        return None
    best, bd = None, 1e9
    for v in SIZE_TIERS:
        d = abs(v - pt)
        if d < bd:
            best, bd = v, d
    return best if bd <= 1.0 else pt


def _snap_line(rule: Optional[str], val: Optional[float]):
    if val is None:
        return rule, val
    if rule == "auto":
        best, bd = None, 1e9
        for v in LINE_TIERS:
            d = abs(v - val)
            if d < bd:
                best, bd = v, d
        return rule, best if bd <= 0.15 else val
    # 固定值 / 最小值：吸附到 0.5 磅
    return rule, round(val * 2) / 2.0


def _snap_pt(v: Optional[float]) -> Optional[float]:
    return None if v is None else round(v * 2) / 2.0


# ---------------------------------------------------------------- 画像主体

def profile_document(path: str, snap: bool = False,
                     min_samples: int = 1, clamp: bool = True,
                     supplements: bool = True) -> dict:
    """
    从一份**已排版文档**逆向提取各结构角色的格式规范。

    这是本 skill 相对"从模板样式表读规范"的补充路径：
    当手头没有集团模板、只有一份"照着排好的报告"时，用它。
    """
    path = os.path.abspath(path)
    pkg = DocxPackage(path)
    styles = StyleTable(pkg.styles_root)
    nodes, items = R.collect_role_items(pkg, styles)
    # 模板实际使用的 Heading 样式才是标题；正文里的「5、侏罗系（J）」
    # 等编号列表不能被角色画像/格式统计算进去。
    try:
        from . import numbering as NUM
        _raw = [it for _arr in items.values() for it in _arr]
        _hs = NUM.detect_heading_numbering(_raw)
        if _hs and R.filter_heading_scheme(nodes, _hs):
            items = {}
            for _it in R.iter_all_paragraphs(pkg, nodes, styles):
                items.setdefault(_it.role, []).append(_it)
    except Exception:
        pass
    base_size = R.base_font_size(pkg, styles)
    structure = R.count_structure(pkg)

    # 目录以前的"封面区"段落不参与 正文/标题/列表 的格式画像。
    #
    # 为什么必须排除（实测，正是"正文两端对齐被识别成左对齐"的根因）：
    # 模板 `技术报告模板1.docx` 的封面签署栏用 `BZ_封面_签字` 样式，它字号不显著
    # 偏大（不是封面标题），也没有编号/大纲级别，于是整组掉进「正文」——
    # 实测正文 10 段里 6 段其实是签署栏（左对齐 + 左缩进 8.1 字符）、2 段两端对齐、
    # 2 段居中。取众数后"左对齐"胜出，正文就被排成左对齐（字号/缩进也一并被带偏）。
    # 封面本来就自成一套版式，不该参与正文画像；而且套用阶段本来就把它划在范围外。
    toc_start = R.toc_start_index(pkg)
    if toc_start > 0:
        _COVER_EXEMPT = {
            R.ROLE_BODY, R.ROLE_HEADING1, R.ROLE_HEADING2,
            R.ROLE_HEADING3, R.ROLE_HEADING4, R.ROLE_LIST_ITEM,
            R.ROLE_FORMULA, R.ROLE_ATTACH, R.ROLE_APPENDIX,
            R.ROLE_FIG_LIST_TITLE, R.ROLE_FIG_LIST_ENTRY,
            R.ROLE_TAB_LIST_TITLE, R.ROLE_TAB_LIST_ENTRY,
            R.ROLE_FIG_CAPTION, R.ROLE_TAB_CAPTION, R.ROLE_PHOTO_CAPTION,
            R.ROLE_TABLE_TEXT,
        }
        items = {
            role: ([it for it in arr if it.index >= toc_start]
                   if role in _COVER_EXEMPT else arr)
            for role, arr in items.items()
        }

    role_specs: dict = {}
    warnings: list = []
    role_counts: dict = {}
    adjustments: list = []

    for role in R.ROLE_ORDER:
        group = items.get(role) or []
        # 空段落不参与统计（它的格式没有语义）
        group = [it for it in group if (it.text or "").strip()]
        role_counts[role] = len(group)
        if len(group) < max(1, min_samples):
            continue

        spec = _profile_group(role, group, base_size, snap,
                              clamp=clamp, adjustments=adjustments)
        if role in R.CAPTION_ROLES:
            # 题注格式按角色统一，不保留个别题注的加粗/斜体例外
            # （例如模板里个别题注被手动取消加粗，不能扩散到输出）。
            spec.pop("by_text", None)
        role_specs[role] = spec
        for w in spec.get("warnings", []):
            warnings.append(w)

    if adjustments:
        warnings.append(
            "源文档有 %d 处格式值超出合理范围（多为生成器的单位错误），"
            "已%s并在 spec.adjustments 里逐条记录" %
            (len(adjustments), "归整" if clamp else "仅标注未改动（--no-clamp）"))

    # 正文对齐不再在识别阶段强制改掉：模板里实际是什么就记录什么。
    # “强制正文两端对齐”作为套用选项（--body-align both）保留，需要时由用户开启；
    # 否则“关闭正文两端对齐”开关对识别出的规范永远无效。

    result = {
        "schema": SCHEMA_VERSION,
        "skill": "report-format",
        "created": datetime.datetime.now().isoformat(timespec="seconds"),
        "source": {
            "kind": "document",              # 从"已排版文档"逆向提取
            "path": path,
            "name": os.path.basename(path),
            "template_path": None,
            "structure": structure,
            "role_counts": role_counts,
        },
        "base_size_pt": base_size,
        "snap": bool(snap),
        "clamp": bool(clamp),
        "adjustments": adjustments,
        "roles": role_specs,
        "warnings": warnings,
    }
    try:
        from . import parts as PARTS
        PARTS.extract_parts(pkg, result)
    except Exception as exc:
        result.setdefault("warnings", []).append(
            "报告分部识别失败（%s: %s）" % (type(exc).__name__, exc))
    if supplements:
        try:
            from . import requirements as REQ
            REQ.apply_supplements(result)
        except Exception as exc:
            result.setdefault("warnings", []).append(
                "补充要求合并失败（%s: %s）" % (type(exc).__name__, exc))
    return result


def _profile_group(role: str, group: list, base_size: float, snap: bool,
                   clamp: bool = True, adjustments: list = None) -> dict:
    """对一个角色的所有段落做逐维度众数统计。"""
    effs = [it.eff for it in group]
    cov: dict = {}
    low: list = []
    warns: list = []

    def _declared(name, values):
        """记录"显式声明"的比例（信息性指标，不是告警依据）。"""
        cov[name] = (round(sum(1 for v in values if v is not None) / len(values), 3)
                     if values else 0.0)

    def _warn_if_split(name, ratio, values):
        """
        只在**取值本身分裂**时告警。

        为什么不能按"声明比例低"告警（实测）：0% 的段落显式声明加粗，
        意味着全篇都按 Word 默认（不加粗）渲染 —— 这是**最一致**的情况，
        早期却报成"不统一"，制造噪音、淹没了真正的问题。
        判据应当是"众数占比"，不是"声明比例"。
        """
        if values and len(values) >= 5 and ratio < 0.6:
            low.append("%s(%.0f%%)" % (name, ratio * 100))

    def take(name, values):
        """只在**已声明**的值里取众数。仅用于没有明确 Word 默认值的维度（字体、字号）。"""
        _declared(name, values)
        val, ratio, _n, _t = _mode(values)
        if val is not None:
            _warn_if_split(name, ratio, values)
        return val

    def take_eff(name, values, default):
        """
        把"未声明"视作 Word 内置默认值之后，再取众数。

        为什么必须这样（实测 bug，很关键）
        ----------------------------------
        **未声明 ≠ 不存在，而是"按 Word 默认渲染"。**
        某报告 143 段正文里：
          · 只有 28% 显式声明了居中，其余未声明（实际渲染为左对齐）；
          · 只有 14% 显式声明了加粗，其余未声明（实际渲染为不加粗）；
          · 只有 6% 显式声明了左缩进 9 字符，其余未声明（实际无缩进）。
        早期版本只在"已声明"的少数里取众数，于是把**少数派**当成了全篇规范：
        整篇正文被排成"仿宋、加粗、居中、左缩进 9 字符" —— 完全错。
        正确做法是先把未声明补成默认值，再取众数。
        """
        _declared(name, values)
        filled = [default if v is None else v for v in values]
        val, ratio, _n, _t = _mode(filled)
        _warn_if_split(name, ratio, values)
        return val

    out: dict = {"n": len(group), "role": role}

    # -- 字符级 --
    # 字体没有可靠的"内置默认"（依赖 docDefaults/主题），所以用 take；
    # 加粗/斜体未声明即"否"，用 take_eff。
    out["cn_font"] = take("cn_font", [e.run.cn_font for e in effs])
    out["en_font"] = take("en_font", [e.run.en_font for e in effs])
    size = take("size_pt", [e.run.size_pt for e in effs])
    if size is None:
        size = base_size
        cov["size_pt"] = 0.0
    out["size_pt"] = _snap_size(size) if snap else size
    out["size_cn"] = pt_to_cn_name(out["size_pt"]) if out["size_pt"] else ""
    out["bold"] = take_eff("bold", [e.run.bold for e in effs], WORD_DEFAULTS["bold"])
    out["italic"] = take_eff("italic", [e.run.italic for e in effs], WORD_DEFAULTS["italic"])

    # -- 段落级 --
    out["align"] = take_eff("align", [e.align for e in effs], WORD_DEFAULTS["align"])

    # 行距：倍数/固定值成对统计（否则会配出"固定值 1.5 磅"）；未声明 = 单倍行距
    line_pairs = [((e.line_rule or "auto"), _key(e.line_value))
                  if e.line_value is not None else None for e in effs]
    _declared("line", line_pairs)
    filled_pairs = [p if p is not None else ("auto", 1.0) for p in line_pairs]
    lp, _lr, _ln, _lt = _mode(filled_pairs)
    _warn_if_split("line", _lr, line_pairs)
    if snap:
        lp = _snap_line(lp[0], lp[1])
    out["line_rule"], out["line_value"] = lp[0], lp[1]

    out["space_before_pt"] = take_eff(
        "space_before_pt", [e.space_before_pt for e in effs],
        WORD_DEFAULTS["space_before_pt"])
    out["space_after_pt"] = take_eff(
        "space_after_pt", [e.space_after_pt for e in effs],
        WORD_DEFAULTS["space_after_pt"])
    # 段前/段后也可能用“行”为单位（模板里常见的 上下空 2 行/1 行）。
    for _lk, _ek in (("space_before_lines", "space_before_lines"),
                     ("space_after_lines", "space_after_lines")):
        _vals = [getattr(e, _ek) for e in effs]
        if any(v is not None for v in _vals):
            _filled = [v if v is not None else 0.0 for v in _vals]
            _v, _r, _n, _t = _mode(_filled)
            out[_lk] = _v

    # 首行缩进：字符值与磅值是两条独立通道，但"未声明"都等于"无缩进"。
    # 定稿规则：非零字符值优先（覆盖磅值，见 ooxml._merge_fmt 的说明）；
    # 字符值为 0 而磅值非 0 时用磅值；两者都为 0 就是无缩进。
    _chars = take_eff("first_line_indent_chars",
                      [e.first_line_indent_chars for e in effs],
                      WORD_DEFAULTS["first_line_indent_chars"])
    _pt = take_eff("first_line_indent_pt",
                   [e.first_line_indent_pt for e in effs], 0.0)
    if _chars:
        out["first_line_indent_chars"], out["first_line_indent_pt"] = _chars, None
    elif _pt:
        out["first_line_indent_chars"], out["first_line_indent_pt"] = None, _pt
    else:
        out["first_line_indent_chars"], out["first_line_indent_pt"] = 0.0, None

    out["hanging_indent_chars"] = take_eff(
        "hanging_indent_chars", [e.hanging_indent_chars for e in effs],
        WORD_DEFAULTS["hanging_indent_chars"])
    out["left_indent_chars"] = take_eff(
        "left_indent_chars", [e.left_indent_chars for e in effs],
        WORD_DEFAULTS["left_indent_chars"])
    # 大纲级别没有"默认值"语义（未声明就是无大纲级别），保持"未声明即跳过"
    out["outline_level"] = take("outline_level", [e.outline_level for e in effs])

    if snap:
        for k in ("space_before_pt", "space_after_pt"):
            out[k] = _snap_pt(out[k])
        for k in ("first_line_indent_chars", "hanging_indent_chars", "left_indent_chars"):
            out[k] = _snap_pt(out[k])

    # 脏数据拦截：把"200 字符缩进"这类源文档单位错误归整掉，并逐条留痕
    _clamp_role(role, out, adjustments if adjustments is not None else [], clamp)

    # 缩进优先级：非零字符值覆盖磅值（Word 的实际行为）
    if out.get("first_line_indent_chars"):
        out["first_line_indent_pt"] = None

    out["style_name"] = ""
    names = Counter(it.style_name for it in group if it.style_name)
    if names:
        out["style_name"] = names.most_common(1)[0][0]

    out["coverage"] = cov
    out["examples"] = [it.text.strip()[:40] for it in group[:3]]
    fmt = _to_parafmt(out)
    out["describe"] = fmt.describe()

    if low:
        msg = ("角色「%s」以下维度在源文档中本身不统一（括号内为众数占比）：%s —— "
               "众数已取多数值，建议人工复核该角色是否本就不统一"
               % (role, "、".join(low)))
        warns.append(msg)
        out["warnings"] = [msg]

    # -- 强调类维度（加粗/斜体）的"少数派"逐段留痕 --
    # 为什么不能一律取众数：加粗往往是**语义**而不是版式 —— 同一角色里，
    # 小标题式的列表项加粗、普通枚举项不加粗。实测勘查设计报告「列表项」加粗
    # 只占 0.636（22 段里 14 段），众数取"加粗"后另外 7 段被错误加粗，其中就
    # 有与加粗段紧邻的同级列表项 —— 同一条列表里两种字形。
    # 处理：把这些"少数派"按**归一化文本**记下来，套用阶段逐段还原成格式源的
    # 真实值。版式类维度（字号/行距/缩进/对齐）仍然按众数统一 —— 那才是"规范"。
    by_text: dict = {}
    # 这几个角色的段落内容由 Word/WPS 在**刷新目录时重新生成**（或本就在套用
    # 范围之外），直接格式留不住 —— 记下来也白记，反而让校验拿一个永远达不到的
    # 期望值（实测：目录条目「附 图：」被报成"加粗期望是、实际否"）。
    #
    # ROLE_BODY（正文）也一并排除（实测用户反馈"有一些正文莫名加粗了"）：
    # 正文的"加粗"在规范里应当是**统一属性**，不该逐段还原。实测某报告的正文里
    # 孤立一段被记成加粗（`本项目为杭州市临安区…不设置地下室。`），套用后在
    # 用户文档里原样复制成了加粗 —— 用户看到的就是"正文莫名其妙变粗"。
    # 列表项/题注/表格文字仍然保留该能力（那些角色里加粗确实常是语义）。
    _EMPH_SKIP = (R.ROLE_TOC_ENTRY, R.ROLE_TOC_TITLE,
                  R.ROLE_COVER_TITLE, R.ROLE_COVER_SUB,
                  R.ROLE_BODY)
    for _dim, _default in ((("bold", WORD_DEFAULTS["bold"]),
                            ("italic", WORD_DEFAULTS["italic"]))
                           if role not in _EMPH_SKIP else ()):
        _filled = [_default if getattr(e.run, _dim) is None else getattr(e.run, _dim)
                   for e in effs]
        if len(set(_filled)) < 2:
            continue
        _ratio = Counter(_filled).most_common(1)[0][1] / float(len(_filled))
        _texts = [R.norm_key(it.text) for it in group]
        _once = Counter(x for x in _texts if x)
        _ex = {}
        for _t, _v in zip(_texts, _filled):
            if not _t or _once[_t] != 1:
                continue
            # 长段落上的"加粗"几乎一定是源文档的转换产物，不是语义强调
            # （PDF 转 Word 常见：某一段漏了 w:b val="0"，继承了样式链里的加粗）。
            # 这类噪音一律不还原，否则套到别的文档上就是"正文莫名变粗"。
            if _dim == "bold" and len(_t) > 60:
                continue
            if bool(_v) != bool(out[_dim]):
                _ex[_t] = bool(_v)
        if _ex:
            by_text[_dim] = _ex
            warns.append(
                "角色「%s」的%s在源文档里本身不一致（众数占比 %.0f%%），"
                "已按段落文本逐段还原 %d 段、未统一为众数"
                % (role, {"bold": "加粗", "italic": "斜体"}.get(_dim, _dim),
                   _ratio * 100, len(_ex)))
    if by_text:
        out["by_text"] = by_text
    if warns:
        out["warnings"] = list(warns)
    return out


def _to_parafmt(d: dict) -> ParaFmt:
    """把画像 dict 还原成 ParaFmt，仅用于生成人类可读描述。"""
    f = ParaFmt()
    for k in PARA_PROPS:
        if k in d:
            setattr(f, k, d[k])
    f.run.cn_font = d.get("cn_font")
    f.run.en_font = d.get("en_font")
    f.run.size_pt = d.get("size_pt")
    f.run.bold = d.get("bold")
    f.run.italic = d.get("italic")
    return f


# ---------------------------------------------------------------- 模板路径

def profile_template(path: str, role_style: Optional[dict] = None,
                     snap: bool = False, clamp: bool = True,
                     supplements: bool = True) -> dict:
    """
    从**范本模板**提取规范：读 styles.xml 里各角色对应样式的定义。

    与 profile_document 的区别：
      * 这里读的是模板**样式表**里的规范定义（权威、干净）；
      * profile_document 读的是文档段落的**实际生效格式**（适用于没有模板时）。

    `role_style` 可覆盖默认映射（当你的模板样式名不是集团那套命名时）。
    """
    path = os.path.abspath(path)
    pkg = DocxPackage(path)
    styles = StyleTable(pkg.styles_root)
    mapping = dict(DEFAULT_TEMPLATE_MAP)
    if role_style:
        mapping.update(role_style)

    structure = R.count_structure(pkg)
    roles_out: dict = {}
    missing: list = []
    adjustments: list = []
    for role, sname in mapping.items():
        sd = styles.get_by_name(sname)
        if sd is None:
            missing.append({"role": role, "style": sname})
            continue
        fmt = styles.resolved(sd.style_id)
        d = _fmt_to_dict(role, fmt, snap)
        _clamp_role(role, d, adjustments, clamp)
        d["style_name"] = sd.name
        d["style_id"] = sd.style_id
        d["n"] = 0
        d["coverage"] = {}
        d["examples"] = []
        roles_out[role] = d

    # 模板正文里用文字写明的规范（如"一级标题，黑体，字号小四…"）
    notes = []
    for p in pkg.body.iter(q("p")):
        from .ooxml import para_text
        t = para_text(p).strip()
        m = re.match(
            r"^\s*(封面|一级标题|二级标题|三级标题|四级标题|正文|图表标题|图题注|表题注|目录[^\s，,]*)\s*[，,]\s*(.+)$", t)
        if m:
            notes.append(t)

    warns = []
    if missing:
        warns.append("模板中找不到以下样式：%s" % "、".join(
            "%s->%s" % (m["role"], m["style"]) for m in missing))

    result = {
        "schema": SCHEMA_VERSION,
        "skill": "report-format",
        "created": datetime.datetime.now().isoformat(timespec="seconds"),
        "source": {
            "kind": "template",
            "path": path,
            "name": os.path.basename(path),
            "template_path": path,        # 套用时需要模板本体并入 styles.xml
            "structure": structure,
            "role_counts": {},
        },
        "base_size_pt": R.base_font_size(pkg, styles),
        "snap": bool(snap),
        "clamp": bool(clamp),
        "adjustments": adjustments,
        "roles": roles_out,
        "missing": missing,
        "declared_spec_notes": notes,
        "warnings": warns,
    }
    try:
        from . import parts as PARTS
        PARTS.extract_parts(pkg, result)
    except Exception as exc:
        result.setdefault("warnings", []).append(
            "报告分部识别失败（%s: %s）" % (type(exc).__name__, exc))
    if supplements:
        try:
            from . import requirements as REQ
            REQ.apply_supplements(result)
        except Exception as exc:
            result.setdefault("warnings", []).append(
                "补充要求合并失败（%s: %s）" % (type(exc).__name__, exc))
    return result


def _fmt_to_dict(role: str, fmt: ParaFmt, snap: bool) -> dict:
    size = fmt.run.size_pt
    if snap:
        size = _snap_size(size)
    rule, val = fmt.line_rule, fmt.line_value
    if snap:
        rule, val = _snap_line(rule, val)
    d = {
        "role": role,
        "cn_font": fmt.run.cn_font,
        "en_font": fmt.run.en_font,
        "size_pt": size,
        "size_cn": pt_to_cn_name(size) if size else "",
        "bold": fmt.run.bold,
        "italic": fmt.run.italic,
        "align": fmt.align,
        "line_rule": rule,
        "line_value": val,
        "space_before_pt": fmt.space_before_pt,
        "space_after_pt": fmt.space_after_pt,
        "space_before_lines": fmt.space_before_lines,
        "space_after_lines": fmt.space_after_lines,
        "first_line_indent_chars": fmt.first_line_indent_chars,
        "first_line_indent_pt": fmt.first_line_indent_pt,
        "hanging_indent_chars": fmt.hanging_indent_chars,
        "left_indent_chars": fmt.left_indent_chars,
        "outline_level": fmt.outline_level,
    }
    if d["first_line_indent_chars"]:
        d["first_line_indent_pt"] = None
    d["describe"] = _to_parafmt(d).describe()
    return d


# ---------------------------------------------------------------- 展示

def enforce_caption_style(spec: dict, mode: str = "center-bold") -> dict:
    """
    强制题注格式：无首行缩进、居中、加粗。

    "题注"在中文技术报告里是**规范硬要求**，不该由源文档的众数决定
    （源文档题注往往左对齐、带首行缩进，照搬就是错的）。
    mode="keep" 时不动。
    """
    if mode == "keep":
        return spec
    changed = []
    for role in (R.ROLE_FIG_CAPTION, R.ROLE_TAB_CAPTION, R.ROLE_PHOTO_CAPTION):
        d = spec.get("roles", {}).get(role)
        if not d:
            continue
        d["align"] = "center"
        d["bold"] = True
        d["first_line_indent_chars"] = 0.0
        d["first_line_indent_pt"] = None
        d["hanging_indent_chars"] = 0.0
        d["left_indent_chars"] = 0.0
        d["caption_style_enforced"] = True
        d["describe"] = _to_parafmt(d).describe()
        changed.append(role)
    if changed:
        spec.setdefault("warnings", []).append(
            "已按规范强制题注格式（无首行缩进/居中/加粗）：%s" % "、".join(changed))
    return spec


def enforce_toc_style(spec: dict, mode: str = "body-like") -> dict:
    """
    目录格式对齐正文：**字体、字号、行距、段前后取自「正文」，首行缩进为 0**。

    为什么不能沿用源文档识别出来的目录格式（实测）：目标文档的目录条目用的是
    `WPSOffice手动目录 1/2/3` 样式，字号 20 半磅（= 五号 10 磅）、宋体，
    与正文的仿宋四号完全不搭 —— 这就是"目录格式很奇怪"的来源。

    * 目录条目：字体/字号/行距/对齐 = 正文；不加粗；首行缩进 0；左缩进 0
    * 目录标题：字体/字号/行距 = 正文；加粗 + 居中（标题惯例）；首行缩进 0
    """
    if mode == "keep":
        return spec
    body = spec.get("roles", {}).get(R.ROLE_BODY)
    if not body:
        return spec
    common = {k: body.get(k) for k in
              ("cn_font", "en_font", "size_pt", "line_rule", "line_value")}
    changed = []
    for role in (R.ROLE_TOC_ENTRY, R.ROLE_TOC_TITLE):
        d = spec.get("roles", {}).get(role)
        if not d:
            continue
        d.update(common)
        d["size_cn"] = body.get("size_cn", "")
        d["bold"] = (role == R.ROLE_TOC_TITLE)
        d["align"] = "center" if role == R.ROLE_TOC_TITLE else (body.get("align") or "left")
        d["space_before_pt"] = 0.0
        d["space_after_pt"] = 0.0
        d["first_line_indent_chars"] = 0.0
        d["first_line_indent_pt"] = None
        d["hanging_indent_chars"] = 0.0
        d["left_indent_chars"] = 0.0
        d["toc_style_enforced"] = True
        d["describe"] = _to_parafmt(d).describe()
        changed.append(role)
    if changed:
        spec.setdefault("warnings", []).append(
            "目录格式已对齐正文（字体/字号/行距取正文，首行无缩进）：%s" % "、".join(changed))
    return spec


def enforce_en_font(spec: dict, font: str = "Times New Roman",
                    force_roles: tuple = None) -> dict:
    """
    给"西文/数字/符号"指定字体（默认 Times New Roman 新罗马）。

    为什么需要（用户要求）：中文报告的正文里，**数字和符号用 Times New Roman**
    是通行规范。`w:rFonts` 里 `w:eastAsia` 管汉字、`w:ascii`/`w:hAnsi` 管数字和
    符号 —— 源文档常常没声明西文字体（`en_font` 为 null），于是数字会落到主题
    默认字体上。

    两种处理：
      * `force_roles`（默认「正文」「列表项」）—— **强制**改成 font，
        哪怕源文档写了别的（源文档常把西文也写成宋体，数字会显得很别扭）；
      * 其余文字类角色 —— 只在**未声明**时补默认值，尊重源文档的显式设置。
    """
    if not font:
        return spec
    force = force_roles if force_roles is not None else (R.ROLE_BODY,
                                                         R.ROLE_LIST_ITEM)
    fill = (R.ROLE_TABLE_TEXT, R.ROLE_FIG_CAPTION, R.ROLE_TAB_CAPTION,
            R.ROLE_PHOTO_CAPTION, R.ROLE_TOC_ENTRY, R.ROLE_HEADING1,
            R.ROLE_HEADING2, R.ROLE_HEADING3, R.ROLE_HEADING4)
    forced, filled = [], []
    for role in force:
        d = (spec.get("roles") or {}).get(role)
        if not d or d.get("en_font") == font:
            continue
        d["en_font"] = font
        d["describe"] = _to_parafmt(d).describe()
        forced.append(role)
    for role in fill:
        d = (spec.get("roles") or {}).get(role)
        if not d or d.get("en_font"):
            continue
        d["en_font"] = font
        d["describe"] = _to_parafmt(d).describe()
        filled.append(role)
    if forced or filled:
        msg = "西文/数字字体已设为 %s" % font
        if forced:
            msg += "（强制：%s）" % "、".join(forced)
        if filled:
            msg += "（源文档未声明，补默认：%s）" % "、".join(filled)
        spec.setdefault("warnings", []).append(msg)
    return spec


def format_table(spec: dict) -> list:
    """把规范渲染成"角色 | 数量 | 字体 | 字号 | 加粗 | 行距 | 缩进 | 段前后 | 对齐"表。"""
    rows = []
    for role in R.ROLE_ORDER:
        d = spec.get("roles", {}).get(role)
        if not d:
            continue
        line = ""
        if d.get("line_rule") == "auto" and d.get("line_value"):
            line = "%g倍" % d["line_value"]
        elif d.get("line_rule") in ("exact", "atLeast") and d.get("line_value"):
            line = "固定%g磅" % d["line_value"] if d["line_rule"] == "exact" else "最小%g磅" % d["line_value"]
        ind = ""
        if d.get("first_line_indent_chars"):
            ind = "首行%g字" % d["first_line_indent_chars"]
        elif d.get("hanging_indent_chars"):
            ind = "悬挂%g字" % d["hanging_indent_chars"]
        sb, sa = d.get("space_before_pt"), d.get("space_after_pt")
        sp = "%s/%s" % ("-" if sb is None else "%g" % sb, "-" if sa is None else "%g" % sa)
        rows.append([
            role,
            str(d.get("n", "")) or "-",
            d.get("cn_font") or "-",
            ("%g" % d["size_pt"] if d.get("size_pt") else "-") +
            ("(%s)" % d["size_cn"] if d.get("size_cn") else ""),
            "是" if d.get("bold") else ("否" if d.get("bold") is False else "-"),
            line or "-",
            ind or "-",
            sp,
            {"left": "左", "center": "中", "right": "右",
             "both": "两端", "distribute": "分散"}.get(d.get("align") or "", "-"),
        ])
    return rows
