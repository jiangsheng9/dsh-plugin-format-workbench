# -*- coding: utf-8 -*-
"""
report-format —— 结构角色识别。

为什么不能按"样式名"判断
------------------------
源文档的 `Body Text` 可能是居中、目标模板的 `Body Text` 是左对齐 ——
同名不同义是常态。按样式名映射会**静默产出错版文档**，且肉眼看不出来。

所以这里靠"编号模式 + 大纲级别 + 字体特征"综合判定结构角色。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Optional

from .ooxml import (DocxPackage, StyleTable, ParaFmt, RunFmt, parse_ppr,
                    effective_fmt, para_text, q, CN_FONT_SIZE,
                    display_math_paragraph)


def iter_block_elements(container):
    """按文档顺序产出块级 p/tbl；递归展开 sdt（内容控件）等容器。

    真实模板常把目录整体放在 `w:sdt` 里（TOC 域），只遍历 body 直接子节点
    会把目录标题、目录条目和 TOC 域全部漏掉。
    """
    for el in container:
        if el.tag in (q("p"), q("tbl")):
            yield el
        elif el.tag in (q("sdt"), q("sdtContent"), q("customXml"),
                        q("smartTag"), q("ins"), q("del"),
                        q("moveFrom"), q("moveTo")):
            yield from iter_block_elements(el)


# ---- 编号模式 ----------------------------------------------------------
# 中文报告惯用：第一章 / 一、 / （一） / 1.1 / 1.1.1 / (1) / 1)
RE_CN_CHAPTER = re.compile(r"^\s*第\s*([一二三四五六七八九十百零〇\d]+)\s*([章篇部分])[\s、.．:：]*(.*)$")
RE_CN_SECTION = re.compile(r"^\s*第\s*([一二三四五六七八九十百零〇\d]+)\s*节[\s、.．:：]*(.*)$")
RE_CN_NUM     = re.compile(r"^\s*([一二三四五六七八九十]+)\s*[、.．)）]\s*(.*)$")
RE_CN_PAREN   = re.compile(r"^\s*[（(]\s*([一二三四五六七八九十]+)\s*[)）]\s*(.*)$")
RE_DOTTED     = re.compile(r"^\s*(\d+(?:\.\d+)+)[\s、.．:：]*(.*)$")
RE_DIGIT_NUM  = re.compile(r"^\s*(\d+)\s*[、.．)）]\s*(.*)$")
RE_PAREN_NUM  = re.compile(r"^\s*[（(]\s*(\d+)\s*[)）]\s*(.*)$")
# 图表标题
RE_FIG_CAP    = re.compile(r"^\s*(图|Fig\.?|Figure)\s*([0-9]+(?:[-.][0-9]+)*)\s*(.*)$", re.I)
RE_TAB_CAP    = re.compile(r"^\s*(表|Tab\.?|Table)\s*([0-9]+(?:[-.][0-9]+)*)\s*(.*)$", re.I)
# 照片类题注（"照片3-1 评估区周边水文地貌"）—— 真实报告里很常见，必须单独成一类
RE_PHOTO_CAP  = re.compile(r"^\s*(照片|影像|Photo)\s*([0-9]+(?:[-.][0-9]+)*)\s*(.*)$", re.I)

FRONT_HEADING_TEXTS = ("前言", "序言", "序", "摘要", "引言", "绪论")


def is_front_heading(text: str) -> bool:
    """不参与章号编号的前置一级标题（如「前言」）。"""
    return re.sub(r"[\s\u3000]+", "", text or "") in FRONT_HEADING_TEXTS


def filter_heading_scheme(nodes: list, scheme: dict) -> int:
    """按模板标题编号方案降级不合规的“标题”（含其下级），返回降级数。

    典型例子：模板 Heading 3 只使用「一、」，正文里的「5、侏罗系（J）」
    只是列表项，不应被正则提升为三级标题并占用自动编号。
    """
    if not scheme:
        return 0
    from . import numbering as NUM
    lvl_of = {ROLE_HEADING1: 1, ROLE_HEADING2: 2,
              ROLE_HEADING3: 3, ROLE_HEADING4: 4}
    n = 0
    blocked_level = 0
    for node in nodes:
        if node.kind != "p":
            continue
        lvl = lvl_of.get(node.role)
        if not lvl:
            continue
        if blocked_level and lvl > blocked_level:
            node.role = ROLE_BODY
            node.level = 0
            node.number = ""
            n += 1
            continue
        blocked_level = 0
        if NUM.heading_allowed(lvl, node.text or "", scheme) is False:
            node.role = ROLE_BODY
            node.level = 0
            node.number = ""
            blocked_level = lvl
            n += 1
    return n
RE_TABLE_HEAD = re.compile(r"^\s*表\s*\d")

# ---- 报告分部（封面之后、正文之前，以及附件/附录）------------------------
FIG_LIST_TITLES = ("图清单", "插图清单", "附图清单", "图目录", "附图目录")
TAB_LIST_TITLES = ("表清单", "表格清单", "附表清单", "表目录", "附表目录")
RE_FIG_LIST_ENTRY = re.compile(
    r"^\s*(图|插图|附图|fig\.?|figure)\s*[0-9A-Za-z一二三四五六七八九十]+"
    r"(?:\s*[-.－]\s*[0-9]+)*[\s.．、:：]", re.I)
RE_TAB_LIST_ENTRY = re.compile(
    r"^\s*(表|附表|tab\.?|table)\s*[0-9A-Za-z一二三四五六七八九十]+"
    r"(?:\s*[-.－]\s*[0-9]+)*[\s.．、:：]", re.I)
RE_ATTACH_HEAD = re.compile(
    r"^\s*(附件|附图|附表)\s*[0-9一二三四五六七八九十]*\s*(?:[：:、.．]|\s|$)")
RE_APPENDIX_HEAD = re.compile(
    r"^\s*附录\s*[A-Za-z0-9一二三四五六七八九十]*\s*(?:[：:、.．]|\s|$)")

# ---- 角色枚举 ----------------------------------------------------------
ROLE_COVER_TITLE = "封面标题"
ROLE_COVER_SUB   = "封面副标题"
ROLE_HEADING1    = "一级标题"
ROLE_HEADING2    = "二级标题"
ROLE_HEADING3    = "三级标题"
ROLE_HEADING4    = "四级标题"
ROLE_BODY        = "正文"
ROLE_FIG_CAPTION = "图题注"
ROLE_TAB_CAPTION = "表题注"
ROLE_PHOTO_CAPTION = "照片题注"
ROLE_TOC_TITLE   = "目录标题"
ROLE_TOC_ENTRY   = "目录条目"
ROLE_TABLE_TEXT  = "表格文字"
ROLE_LIST_ITEM   = "列表项"
ROLE_FORMULA     = "公式"
ROLE_FIG_LIST_TITLE = "图清单标题"
ROLE_FIG_LIST_ENTRY = "图清单条目"
ROLE_TAB_LIST_TITLE = "表清单标题"
ROLE_TAB_LIST_ENTRY = "表清单条目"
ROLE_ATTACH      = "附件标题"
ROLE_APPENDIX    = "附录标题"
ROLE_EMPTY       = "空段落"
ROLE_OTHER       = "其他"

HEADING_ROLES = (ROLE_HEADING1, ROLE_HEADING2, ROLE_HEADING3, ROLE_HEADING4)

# 样式名里直接写着角色名时，用它定层级。
# 为什么必须加这条（实测踩坑）：本 skill 排完版后会生成 RF_一级标题/RF_二级标题
# 这类样式，它们都含"标题"二字却都不含数字 —— 若只按 `"标题" in style_name`
# 再抓第一个数字，会**全部落回一级标题**，导致"排版后再校验"时角色归属整体错乱
# （实测表现为：二级标题被当成一级标题，合规率假性只有 60%）。
ROLE_HEADING_LEVEL = {
    ROLE_HEADING1: 1, ROLE_HEADING2: 2, ROLE_HEADING3: 3, ROLE_HEADING4: 4,
}

# 所有角色名，按长度降序（用于从样式名回读角色）
_ALL_ROLE_NAMES = tuple(sorted(
    (ROLE_COVER_TITLE, ROLE_COVER_SUB, ROLE_HEADING1, ROLE_HEADING2,
     ROLE_HEADING3, ROLE_HEADING4, ROLE_BODY, ROLE_FIG_CAPTION,
     ROLE_TAB_CAPTION, ROLE_PHOTO_CAPTION, ROLE_TOC_TITLE, ROLE_TOC_ENTRY,
     ROLE_TABLE_TEXT, ROLE_LIST_ITEM, ROLE_FORMULA,
     ROLE_FIG_LIST_TITLE, ROLE_FIG_LIST_ENTRY,
     ROLE_TAB_LIST_TITLE, ROLE_TAB_LIST_ENTRY,
     ROLE_ATTACH, ROLE_APPENDIX),
    key=len, reverse=True))


def role_from_style_name(style_name: str):
    """
    样式名里直接写着角色名时，直接回读该角色。

    为什么必须有这条（实测踩坑，很关键）
    ------------------------------------
    排版会把段落的字号改掉（例如把原本很小的"三、会议时间地点"套成黑体二号），
    而**字号又参与角色判定**（"字号明显大于正文基准"会被判为封面标题）。
    于是"排版 → 再识别"会出现角色漂移：同一段落排版前是一级标题、排版后变成
    封面副标题。实测表现为 template 用例里 1 个段落合规率假性 0%。

    解法是给"我们自己写过样式名"的段落一个**最高优先级**的结构性依据：
    样式名 = 角色名，识别结果就与重新识别无关了。
    这同时带来一个有用的性质：**本 skill 是幂等的** ——
    对已排版的文档再套一次，结果不变。

    只认 `角色名`、`前缀_角色名`、`前缀-角色名` 三种形态，
    避免把"A_正文附录"这类样式误判成正文。
    """
    s = (style_name or "").strip()
    if not s:
        return None
    for role in _ALL_ROLE_NAMES:
        if s == role or s.endswith("_" + role) or s.endswith("-" + role):
            return role
    return None


def toc_entry_level(style_name: str, text: str) -> int:
    """目录条目的层级：优先 Word 的 toc 1/2/3 样式，其次标题编号形态。"""
    sn = (style_name or "").strip().lower()
    m = re.search(r"(?:toc|目录|手动目录|table of figures|table of tables)"
                  r"[^0-9]{0,8}([1-9])\s*$", sn)
    if m:
        return int(m.group(1))
    t = (text or "").strip()
    if re.match(r"^(第\s*[一二三四五六七八九十百零〇\d]+\s*[章篇部分]|"
                r"附录|附件|附图|附表|结论|参考文献)", t):
        return 1
    m = re.match(r"^\d+(?:\.\d+)+", t)
    if m:
        return min(4, m.group(0).count(".") + 1)
    m = re.match(r"^[一二三四五六七八九十]+\s*[、.．]", t)
    if m:
        return 1
    return 1

# 稳定展示 / 套用顺序（也是输出的角色顺序）
ROLE_ORDER = (
    ROLE_COVER_TITLE, ROLE_COVER_SUB,
    ROLE_HEADING1, ROLE_HEADING2, ROLE_HEADING3, ROLE_HEADING4,
    ROLE_BODY, ROLE_LIST_ITEM,
    ROLE_FORMULA,
    ROLE_FIG_CAPTION, ROLE_TAB_CAPTION, ROLE_PHOTO_CAPTION,
    ROLE_TOC_TITLE, ROLE_TOC_ENTRY,
    ROLE_FIG_LIST_TITLE, ROLE_FIG_LIST_ENTRY,
    ROLE_TAB_LIST_TITLE, ROLE_TAB_LIST_ENTRY,
    ROLE_ATTACH, ROLE_APPENDIX,
    ROLE_TABLE_TEXT,
)

# 不参与"格式画像"的角色（空段落/其他没有稳定格式语义）
ROLE_SKIP_PROFILE = (ROLE_EMPTY, ROLE_OTHER)


@dataclass
class DocNode:
    """文档里的一个块级节点（段落或表格）。"""
    index: int
    kind: str                     # "p" | "tbl"
    text: str = ""
    role: str = ROLE_OTHER
    level: int = 0
    number: str = ""
    effective: Optional[ParaFmt] = None
    style_name: str = ""
    elem: object = None
    row_count: int = 0
    col_count: int = 0
    in_table: bool = False

    def __repr__(self):
        return "<%s %s %s %r>" % (self.kind, self.role, self.number, self.text[:24])


@dataclass
class RoleItem:
    """一个"属于某角色"的段落记录（格式画像的输入单元）。"""
    elem: object
    role: str
    eff: ParaFmt
    text: str = ""
    style_name: str = ""
    in_table: bool = False
    index: int = 0                # 所属块的 DocNode.index，用于范围过滤


def _num_to_int(s: str) -> Optional[int]:
    """中文数字 / 阿拉伯数字 -> int。"""
    if s.isdigit():
        return int(s)
    cn = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7,
          "八": 8, "九": 9, "十": 10}
    if s in cn:
        return cn[s]
    if s.startswith("十") and len(s) == 2:
        return 10 + cn.get(s[1], 0)
    if "十" in s:
        a, _, b = s.partition("十")
        return cn.get(a, 1) * 10 + (cn.get(b, 0) if b else 0)
    return None


def classify_paragraph(text: str, eff: ParaFmt, style_name: str,
                       in_toc: bool = False, near_image: bool = False,
                       eff_size: Optional[float] = None,
                       base_size: float = 12.0,
                       before_toc: bool = False,
                       parent_number: str = "",
                       has_math: bool = False,
                       parent_level: int = 0,
                       cn_ord_level: int = 0) -> tuple:
    """
    返回 (role, level, number)。

    判定顺序刻意设计为"结构优先、样式兜底"：
      1) 目录区 / 图表题注（最特殊，先拦掉）
      2) 编号模式（最可靠，跨文档通用）
      3) 大纲级别 outlineLvl / heading 样式
      4) 字体特征（标题通常更大/加粗）
    """
    t = (text or "").strip()
    if not t:
        return ROLE_EMPTY, 0, ""

    # ---- 0) 样式名即角色名：最高优先级（保证"排版后重新识别"结果稳定）----
    preset = role_from_style_name(style_name)
    if preset:
        return preset, ROLE_HEADING_LEVEL.get(preset, 0), ""

    sn = (style_name or "").lower()
    size = eff_size if eff_size is not None else (
        eff.run.size_pt if (eff and eff.run) else None)
    bold = eff.run.bold if (eff and eff.run) else None

    # ---- 目录标题 ----
    if in_toc:
        if t.replace(" ", "").replace("\u3000", "") in ("目录", "目次", "contents"):
            return ROLE_TOC_TITLE, 1, ""
        return ROLE_TOC_ENTRY, 0, ""
    if t.replace(" ", "").replace("\u3000", "") in ("目录", "目次"):
        return ROLE_TOC_TITLE, 1, ""

    # ---- 独立公式段（OMML）----
    if has_math:
        return ROLE_FORMULA, 0, ""

    # ---- 封面区：靠字号显著大于正文来判定 ----
    # 必须结合长度与"是否像正文"一起判断，不能只看字号。
    # 实测教训：PDF 转出的文档正文用 Body Text 声明四号(14磅)、全局基准五号
    # (10.5磅)，字号差 3.5 磅恰好越过"大 4 磅"的旧阈值，于是几乎所有正文段落
    # 都被误判为封面副标题。修正为两条同时成立才算封面：
    #   ① 字号明显大于基准；② 内容形态像封面（够短、且不是完整句子）。
    if before_toc and size is not None and size >= base_size + 4:
        looks_like_body = (len(t) > 40 or t.endswith(("。", "；", "！", "？")))
        if not looks_like_body:
            if size >= base_size + 8:
                return ROLE_COVER_TITLE, 1, ""
            return ROLE_COVER_SUB, 2, ""

    # ---- 图表题注（先于编号判断，避免"图1.1"被当成层级编号）----
    # 照片要先于"图"判断（"照片"里不含"图"，但规则顺序上先判更清楚）
    m = RE_PHOTO_CAP.match(t)
    if m and len(t) <= 60 and not before_toc:
        return ROLE_PHOTO_CAPTION, 0, m.group(2)
    m = RE_FIG_CAP.match(t)
    if m and len(t) <= 60 and not before_toc:
        return ROLE_FIG_CAPTION, 0, m.group(2)
    m = RE_TAB_CAP.match(t)
    if m and len(t) <= 60 and not before_toc:
        return ROLE_TAB_CAPTION, 0, m.group(2)

    # ---- 附件 / 附录 / 附图 / 附表 一级标题 ----
    if (not before_toc and len(t) <= 60
            and not re.search(r"[。；;]$", t)):
        if RE_ATTACH_HEAD.match(t):
            return ROLE_ATTACH, 1, ""
        if RE_APPENDIX_HEAD.match(t):
            return ROLE_APPENDIX, 1, ""

    # ---- 前言/序言等前置一级标题（不参与章号计数）----
    if not before_toc and is_front_heading(t):
        return ROLE_HEADING1, 1, ""

    # ---- 显式标题样式/大纲级别，优先于文本编号 ----
    hl = _explicit_heading_level(eff, style_name, size, base_size)
    if hl == 0:
        hl = _font_heading_level(t, eff, size, base_size)
    if hl > 0:
        role = {1: ROLE_HEADING1, 2: ROLE_HEADING2, 3: ROLE_HEADING3}.get(hl, ROLE_HEADING4)
        mnum = (RE_CN_CHAPTER.match(t) or RE_DOTTED.match(t) or RE_CN_NUM.match(t))
        num = mnum.group(1) if mnum else ""
        if mnum and RE_DOTTED.match(t):
            hl2 = min(RE_DOTTED.match(t).group(1).count(".") + 1, 4)
            hl = max(hl, hl2)
            role = {1: ROLE_HEADING1, 2: ROLE_HEADING2, 3: ROLE_HEADING3}.get(hl, ROLE_HEADING4)
        return role, hl, num

    # ---- 第一章 ----
    m = RE_CN_CHAPTER.match(t)
    if m and len(m.group(3)) <= 60:
        return ROLE_HEADING1, 1, m.group(1)

    # ---- 第一节 ----
    m = RE_CN_SECTION.match(t)
    if m and len(m.group(2)) <= 60:
        return ROLE_HEADING2, 2, m.group(1)

    # ---- 1.1.1 形式（点分编号），但不能是"1、xxx"那种列表项 ----
    m = RE_DOTTED.match(t)
    if m and len(m.group(2)) <= 60:
        lvl = min(m.group(1).count(".") + 1, 4)
        return {1: ROLE_HEADING1, 2: ROLE_HEADING2, 3: ROLE_HEADING3,
                4: ROLE_HEADING4}[lvl], lvl, m.group(1)

    # ---- 一、 形式：短句且非句末标点收尾，才当标题 ----
    m = RE_CN_NUM.match(t)
    if m and len(m.group(2)) <= 30 and not re.search(r"[。；;]$", m.group(2)):
        if cn_ord_level > 0:
            lvl = cn_ord_level
        else:
            lvl = min(parent_level + 1, 4) if parent_level > 0 else 1
        role = {1: ROLE_HEADING1, 2: ROLE_HEADING2, 3: ROLE_HEADING3,
                4: ROLE_HEADING4}.get(lvl, ROLE_HEADING1)
        return role, lvl, m.group(1)
    m = RE_CN_PAREN.match(t)
    if m and len(m.group(2)) <= 30 and not re.search(r"[。；;]$", m.group(2)):
        lvl = min(parent_level + 1, 4) if parent_level > 0 else 2
        role = {1: ROLE_HEADING1, 2: ROLE_HEADING2, 3: ROLE_HEADING3,
                4: ROLE_HEADING4}.get(lvl, ROLE_HEADING2)
        return role, lvl, m.group(1)

    # ---- 样式名兜底 ----
    if "toc" in sn:
        return ROLE_TOC_ENTRY, 0, ""
    if "表题注" in (style_name or ""):
        return ROLE_TAB_CAPTION, 0, ""
    if "照片题注" in (style_name or ""):
        return ROLE_PHOTO_CAPTION, 0, ""
    if "图题注" in (style_name or ""):
        return ROLE_FIG_CAPTION, 0, ""
    if "caption" in sn or "题注" in (style_name or ""):
        return ROLE_FIG_CAPTION, 0, ""

    # ---- 数字编号 1、 / （1）----
    # 关键：若最近的祖先标题本身是点分数字（如 4.2.1），那么 "1、xxx"
    # 属于该标题下的列表项，而不是同级标题。
    parent_is_dotted = bool(parent_number and RE_DOTTED.match(parent_number.strip()))
    dotted_parent_num = RE_DOTTED.match(parent_number.strip()) if parent_is_dotted else None
    dotted_depth = dotted_parent_num.group(1).count(".") + 1 if dotted_parent_num else 0

    m = RE_DIGIT_NUM.match(t)
    if m and len(m.group(2)) <= 30 and not re.search(r"[。；;]$", m.group(2)):
        if parent_is_dotted:
            return ROLE_LIST_ITEM, 0, m.group(1)
        return ROLE_HEADING3, 3, m.group(1)
    m = RE_PAREN_NUM.match(t)
    if m and len(m.group(2)) <= 30 and not re.search(r"[。；;]$", m.group(2)):
        if parent_is_dotted and dotted_depth >= 2:
            return ROLE_LIST_ITEM, 0, m.group(1)
        return ROLE_HEADING4, 4, m.group(1)

    return ROLE_BODY, 0, ""


def _is_sentence_end(text: str) -> bool:
    return bool(text) and text[-1] in "。；;：:！!？?，,、）)】」》”\"'"


def _explicit_heading_level(eff: ParaFmt, style_name: str,
                            eff_size: Optional[float] = None,
                            base_size: float = 12.0) -> int:
    """
    判断段落是否被"显式声明"为标题，返回层级 1..4，否则 0。

    这是区分"目录条目"和"正文标题"的关键：
      目录条目  -> 样式 toc 1/2/3，无 outlineLvl
      正文标题  -> 样式 heading N 或 outlineLvl=0/1/2
    两者文本长得一模一样（都含"第一章 前言"），只能靠这个区分。
    """
    sn = (style_name or "").lower()
    if "toc" in sn or "目录" in (style_name or ""):
        return 0
    # 样式名里直接写着中文角色名（如 "RF_二级标题"、"BZ_二级标题"）——
    # 这是比"抓第一个数字"可靠得多的层级依据，必须排在它前面。
    for _role, _lvl in ROLE_HEADING_LEVEL.items():
        if _role in (style_name or ""):
            return _lvl
    if eff is not None and eff.outline_level is not None and eff.outline_level < 9:
        return min(eff.outline_level + 1, 4)
    if re.search(r"(^|[^a-z])(heading|title)\s*\d", sn) or "标题" in (style_name or ""):
        m = re.search(r"(\d+)", sn)
        return min(int(m.group(1)), 4) if m else 1
    return 0


def _font_heading_level(text: str, eff: ParaFmt,
                        eff_size: Optional[float],
                        base_size: float) -> int:
    """
    仅凭字体特征推断标题层级（弱证据，条件从严）。

    为什么这么严：实测正文数据句
        "1075.71公顷，分别占交通运输用地总面积的0%、57.33%和 41.94%。"
    曾被误判为标题 —— 因为只看"字号比正文大 4 磅"。
    现在要求：不含句读标点、足够短、且加粗，三条同时满足才认。
    """
    if eff_size is None or eff_size < base_size + 4:
        return 0
    t = (text or "").strip()
    if not t or len(t) > 30:
        return 0
    if re.search(r"[。；;，,、：:！!？?]", t):
        return 0
    if _is_sentence_end(t):
        return 0
    if not (eff and eff.run and eff.run.bold):
        return 0
    return 1


def base_font_size(pkg: DocxPackage, styles: StyleTable) -> float:
    """取正文基准字号（按文字量加权的众数字号），用于兜底判断标题。"""
    from collections import Counter
    counter: Counter = Counter()
    for p in pkg.body.iter(q("p")):
        eff = effective_fmt(parse_ppr(p.find(q("pPr"))), styles, p)
        if eff.run and eff.run.size_pt:
            text_len = len(para_text(p).strip())
            counter[eff.run.size_pt] += max(1, text_len)
    return counter.most_common(1)[0][0] if counter else 12.0


def _front_list_role(text: str, mode: Optional[str]):
    """目录之后、正文之前的图/表清单识别。"""
    t = (text or "").strip().replace(" ", "").replace("\u3000", "")
    if t in FIG_LIST_TITLES:
        return ROLE_FIG_LIST_TITLE, "fig"
    if t in TAB_LIST_TITLES:
        return ROLE_TAB_LIST_TITLE, "tab"
    if mode == "fig" and RE_FIG_LIST_ENTRY.match(text or ""):
        return ROLE_FIG_LIST_ENTRY, mode
    if mode == "tab" and RE_TAB_LIST_ENTRY.match(text or ""):
        return ROLE_TAB_LIST_ENTRY, mode
    return None, mode


def build_outline(pkg: DocxPackage, styles: Optional[StyleTable] = None) -> list:
    """
    把 body 展平成 DocNode 序列，并为每个段落算出角色。

    目录区怎么划定（重要）
    ----------------------
    优先用 **TOC 域的起止位置**（`fldChar begin/end` + `instrText`），这是结构性证据，
    100% 可靠。**不要**再用"遇到带大纲级别的段落就认为目录结束"那种启发式：
    实测踩坑 —— 一份未排版的勘查设计报告，标题既没有大纲级别也没有标题样式，
    启发式永远退不出目录状态，结果 **483 个块里 425 个被判成"目录条目"**，
    一个标题都没识别出来。只有在文档里根本没有 TOC 域时才退回启发式。
    """
    styles = styles or StyleTable(pkg.styles_root)
    body = pkg.body
    nodes: list = []
    base_size = base_font_size(pkg, styles)
    from .listnum import ListNumbering
    lister = ListNumbering(pkg)

    toc_start = toc_start_index(pkg)
    toc_end = toc_end_index(pkg)
    has_toc_field = toc_start >= 0
    if has_toc_field and toc_end < toc_start:
        toc_end = toc_start

    # 无 TOC 域时用的启发式状态机（保留原实现）
    in_toc = False
    toc_done = False
    toc_entry_count = 0
    cover_done = False
    front_list_mode = None

    block_index = 0
    parent_number = ""
    parent_level = 0
    cn_ord_level = 0
    for el in iter_block_elements(body):
        tag = el.tag
        if tag == q("tbl"):
            rows = el.findall(q("tr"))
            cols = max((len(r.findall(q("tc"))) for r in rows), default=0)
            nodes.append(DocNode(index=block_index, kind="tbl", role=ROLE_TABLE_TEXT,
                                 elem=el, row_count=len(rows), col_count=cols))
            block_index += 1
            cover_done = True
            continue
        if tag != q("p"):
            continue

        txt = para_text(el)
        pf = parse_ppr(el.find(q("pPr")))
        eff = effective_fmt(pf, styles, el)
        sname = eff.style_name or ""
        eff_size = eff.run.size_pt if eff.run else None
        flat = txt.strip().replace(" ", "").replace("\u3000", "")
        disp_math = display_math_paragraph(el)
        auto_num = lister.advance(pf.num_id, pf.ilvl) if pf.num_id else ""

        if has_toc_field:
            # ---- ① 目录之前：封面区 ----
            if block_index < toc_start:
                role, level, num = classify_paragraph(
                    txt, eff, sname, eff_size=eff_size, base_size=base_size,
                    before_toc=True, parent_number=parent_number,
                    has_math=disp_math, parent_level=parent_level,
                    cn_ord_level=cn_ord_level)
                nodes.append(DocNode(index=block_index, kind="p", text=txt, role=role,
                                     level=level, number=num, effective=eff,
                                     style_name=sname, elem=el))
                block_index += 1
                continue
            # ---- ② 目录区内：标题 + 条目 ----
            if block_index <= toc_end:
                role = (ROLE_TOC_TITLE if flat in ("目录", "目次", "contents")
                        else ROLE_TOC_ENTRY)
                nodes.append(DocNode(index=block_index, kind="p", text=txt, role=role,
                                     level=1 if role == ROLE_TOC_TITLE else 0,
                                     effective=eff, style_name=sname, elem=el))
                block_index += 1
                continue
            # ---- ③ 目录之后：正常分类 ----
            list_role, new_mode = _front_list_role(txt, front_list_mode)
            if list_role is not None:
                front_list_mode = new_mode
                role, level, num = list_role, 0, ""
            else:
                if txt.strip():
                    front_list_mode = None
                role, level, num = classify_paragraph(
                    txt, eff, sname, eff_size=eff_size, base_size=base_size,
                    before_toc=False, parent_number=parent_number,
                    has_math=disp_math, parent_level=parent_level,
                    cn_ord_level=cn_ord_level)
            if role in HEADING_ROLES and not num and auto_num:
                num = auto_num
            if role in HEADING_ROLES:
                parent_number = num or parent_number
                parent_level = level or parent_level
                if role in (ROLE_HEADING1, ROLE_HEADING2):
                    cn_ord_level = 0
                if RE_CN_NUM.match(txt.strip()):
                    cn_ord_level = level
            nodes.append(DocNode(index=block_index, kind="p", text=txt, role=role,
                                 level=level, number=num, effective=eff,
                                 style_name=sname, elem=el))
            block_index += 1
            continue

        # ---- 没有 TOC 域：退回启发式状态机 ----
        if not in_toc and not toc_done and flat in ("目录", "目次", "contents"):
            in_toc = True
            nodes.append(DocNode(index=block_index, kind="p", text=txt,
                                 role=ROLE_TOC_TITLE, level=1, effective=eff,
                                 style_name=sname, elem=el))
            block_index += 1
            continue
        if in_toc:
            hl = _explicit_heading_level(eff, sname, None, base_size)
            is_toc_style = "toc" in sname.lower()
            if toc_entry_count >= 3 and hl > 0:
                in_toc = False
                toc_done = True
                role, level, num = classify_paragraph(
                    txt, eff, sname, in_toc=False, has_math=disp_math,
                    parent_number=parent_number, parent_level=parent_level,
                    cn_ord_level=cn_ord_level)
            else:
                if is_toc_style or RE_CN_CHAPTER.match(txt.strip()) or \
                   RE_DOTTED.match(txt.strip()):
                    toc_entry_count += 1
                role, level, num = ROLE_TOC_ENTRY, 0, ""
            nodes.append(DocNode(index=block_index, kind="p", text=txt, role=role,
                                 level=level, number=num, effective=eff,
                                 style_name=sname, elem=el, in_table=False))
            block_index += 1
            continue

        role, level, num = classify_paragraph(
            txt, eff, sname, eff_size=eff_size, base_size=base_size,
            before_toc=(not toc_done and not cover_done), parent_number=parent_number,
            has_math=disp_math, parent_level=parent_level,
            cn_ord_level=cn_ord_level)
        if role in HEADING_ROLES and not num and auto_num:
            num = auto_num
        if role in HEADING_ROLES:
            parent_number = num or parent_number
            parent_level = level or parent_level
            if role in (ROLE_HEADING1, ROLE_HEADING2):
                cn_ord_level = 0
            if RE_CN_NUM.match(txt.strip()):
                cn_ord_level = level
            cover_done = True
            if not in_toc:
                toc_done = True
        nodes.append(DocNode(index=block_index, kind="p", text=txt, role=role,
                             level=level, number=num, effective=eff,
                             style_name=sname, elem=el))
        block_index += 1
    return nodes


CAPTION_ROLES = (ROLE_FIG_CAPTION, ROLE_TAB_CAPTION, ROLE_PHOTO_CAPTION)


def iter_all_paragraphs(pkg: DocxPackage, nodes: list, styles=None,
                        base_size: float = None) -> list:
    """
    按**文档顺序**返回所有段落（含表格单元格里的），并给出结构角色。

    为什么表格里的段落也要分类：实测真实报告的**照片题注是放在一个单元格里的**
    （"照片3-4  评估区光伏阵列及附属设施"），早期把表格内段落一律当"表格文字"，
    于是这条题注既没被识别、正文里对它的引用也没法建立 —— 用户反馈的
    "正文中题注没有交叉引用"正是这里漏的。
    只对**题注类角色**做区分，其余一律归"表格文字"，避免把表头/数据误判成标题。
    """
    if styles is None:
        styles = StyleTable(pkg.styles_root)
    if base_size is None:
        base_size = base_font_size(pkg, styles)
    out: list = []
    for n in nodes:
        if n.kind == "p":
            out.append(RoleItem(elem=n.elem, role=n.role,
                                eff=n.effective or ParaFmt(), text=n.text,
                                style_name=n.style_name, index=n.index))
            continue
        for p in n.elem.iter(q("p")):
            eff = effective_fmt(parse_ppr(p.find(q("pPr"))), styles, p)
            t = para_text(p)
            role = ROLE_TABLE_TEXT
            if t.strip():
                r2, _lvl, _num = classify_paragraph(
                    t, eff, eff.style_name or "",
                    eff_size=eff.run.size_pt if eff.run else None,
                    base_size=base_size)
                if r2 in CAPTION_ROLES:
                    role = r2
            out.append(RoleItem(elem=p, role=role, eff=eff, text=t,
                                style_name=eff.style_name or "", in_table=True,
                                index=n.index))
    return out


def collect_role_items(pkg: DocxPackage,
                       styles: Optional[StyleTable] = None) -> tuple:
    """
    汇总"每个角色下的所有段落"，作为格式画像的输入。

    返回 (nodes, items_by_role)
    """
    styles = styles or StyleTable(pkg.styles_root)
    nodes = build_outline(pkg, styles)
    items: dict = {}
    for it in iter_all_paragraphs(pkg, nodes, styles):
        items.setdefault(it.role, []).append(it)
    return nodes, items


def summarize(nodes: list) -> dict:
    from collections import Counter
    return dict(Counter(n.role for n in nodes))


def is_chapter_heading(text: str) -> bool:
    r"""文本是不是"第X章"（而不是"第X篇/部分"）。

    为什么需要：勘查设计类报告用**篇 / 章两级**结构，且每篇内的章号
    重新从"第一章"开始（第一篇：第一章…第七章；第二篇：第一章…第三章）。
    题注按章编号时如果连"篇"也计进章号，第二篇里的题注就会算成
    "第8章" → 表8-1，全错。
    """
    m = RE_CN_CHAPTER.match((text or "").strip())
    return bool(m and m.group(2) == "章")


def is_part_heading(text: str) -> bool:
    r"""文本是不是"第X篇/第X部分"（篇级标题，章号不在它下面继续累加）。"""
    m = RE_CN_CHAPTER.match((text or "").strip())
    return bool(m and m.group(2) in ("篇", "部", "分"))


def toc_start_index(pkg: DocxPackage) -> int:
    """
    返回"目录起点"所在的块序号（p/tbl 计数，与 DocNode.index 同一套编号）。

    取"目录标题段落"与"TOC 域起始段落"里**靠前**的那个 —— 因为要求是
    "目录及其之后都要调整"，目录标题本身也在范围内。
    返回 -1 表示没有目录。
    """
    body = pkg.body
    cur = -1
    for el in iter_block_elements(body):
        if el.tag not in (q("p"), q("tbl")):
            continue
        cur += 1
        if el.tag != q("p"):
            continue
        flat = para_text(el).strip().replace(" ", "").replace("\u3000", "")
        if flat in ("目录", "目次", "contents"):
            return cur
        for node in el.iter():
            if node.tag == q("instrText") and node.text:
                if node.text.strip().upper().startswith("TOC"):
                    return cur
    return -1


def toc_end_index(pkg: DocxPackage) -> int:
    """
    返回"目录域结束"所在的块序号（p/tbl 计数，与 DocNode.index 同一套编号）。

    为什么要按**域**找边界而不是按文本猜：目录条目文本可以千奇百怪，
    但 TOC 域的 begin/end 是结构性的、100% 可靠。找不到完整域时才退回到
    "最后一个含 PAGEREF 的段落"（目录条目里一定有 PAGEREF）。
    返回 -1 表示文档里没有目录 —— 此时"目录之后"就等于"全文"。
    """
    body = pkg.body
    depth = 0
    toc_start = None
    cur = -1
    last_pageref = -1
    for el in iter_block_elements(body):
        if el.tag not in (q("p"), q("tbl")):
            continue
        cur += 1
        if el.tag != q("p"):
            continue
        for node in el.iter():
            if node.tag == q("fldChar"):
                t = node.get(q("fldCharType"))
                if t == "begin":
                    depth += 1
                elif t == "end":
                    depth = max(0, depth - 1)
                    if toc_start is not None and depth == 0:
                        return cur
            elif node.tag == q("instrText") and node.text:
                txt = node.text.strip().upper()
                if toc_start is None and txt.startswith("TOC"):
                    toc_start = cur
                if "PAGEREF" in txt:
                    last_pageref = cur
    if toc_start is not None and last_pageref >= toc_start:
        return last_pageref
    return -1


def count_structure(pkg: DocxPackage) -> dict:
    """结构计数，用于校验"排版没有破坏文档"（图片/表格/段落是否减少）。"""
    body = pkg.body
    drawings = len(list(body.iter(q("drawing")))) + len(list(body.iter(q("pict"))))
    return {
        "paragraphs": len(list(body.iter(q("p")))),
        "tables": len(list(body.iter(q("tbl")))),
        "images": drawings,
    }


def outline_lines(nodes: list, limit: int = 400) -> list:
    out = []
    for n in nodes:
        if n.kind == "tbl":
            out.append("[表格 %dx%d]" % (n.row_count, n.col_count))
            continue
        if n.role == ROLE_EMPTY:
            continue
        out.append("%-8s L%d %-10s %-22s | %s" % (
            n.role, n.level, n.number[:10], (n.style_name or "-")[:22], n.text[:70]))
        if len(out) >= limit:
            break
    return out


# ---------------------------------------------------------------- 文本归一

_WS_RE = re.compile(r"\s+")
# 段首的列表编号前缀（"（1）"、"1、"、"1."）—— 归一化时剥掉。
# 因为"手打编号"与"自动编号"是同一段的两种写法，回查格式源时必须视为同一段。
_LIST_PREFIX_RE = re.compile(r"^[（(]\s*[0-9一二三四五六七八九十]+\s*[）)]")
_LIST_PREFIX2_RE = re.compile(r"^[0-9]+\s*[、.．]")
# 标题编号前缀（"第一章"、"第一篇/第一部分"、"1.1"）—— 同样要在归一化时剥掉。
# 为什么：`--number-headings` 会把标题的手打编号删掉、改由 Word 自动编号，
# 于是同一段在格式源里是「第一篇  勘查部分」、在产出里是「勘查部分」。
# 不剥前缀就回查不到（实测：篇标题的加粗还原对不上，误报 2 段不合规）。
_HEAD_NUM_RE = re.compile(r"^第\s*[一二三四五六七八九十百零〇\d]+\s*(?:部分|[章篇])"
                          r"\s*[、.．:：]?")
_DOTTED_NUM_RE = re.compile(r"^\d+(?:\.\d+){1,3}(?=\S)")


def norm_key(text: str) -> str:
    """
    段落文本归一化 —— 用于"按文本回查格式源里的同一段"。

    使用场景：格式源与目标往往是**同一份报告**的"已排版版 / 未排版版"
    （实测：勘查设计模板.doc 与 勘查设计模板-未排版.doc）。这时按段落文本
    回查格式源，比"按结构猜角色"准确得多 —— 角色是有限的桶，而桶里的段落
    可以有不同的**语义性**格式（同样是列表项，小标题式的加粗、普通枚举不加粗）。

    归一化只做**不改变语义**的等价替换：去掉全部空白、圆括号统一全角、
    剥掉段首的列表编号前缀（"（1）"/"1、"，手打与自动编号的同一段要能对上）。
    """
    t = _WS_RE.sub("", text or "")
    t = t.replace("(", "（").replace(")", "）")
    t = _LIST_PREFIX_RE.sub("", t)
    t = _LIST_PREFIX2_RE.sub("", t)
    t = _HEAD_NUM_RE.sub("", t)
    t = _DOTTED_NUM_RE.sub("", t)
    return t
