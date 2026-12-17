# -*- coding: utf-8 -*-
"""
report-format —— 自动编号与题注自动化。

三条能力
--------
1) **章节标题自动编号**：把"第%1章 / %1.%2 / %1.%2.%3"绑到标题样式上，
   并删掉正文里手打的编号，这样插入一章后面全部自动更新。
2) **题注自动编号**：把"图2-1 xxx"改写成域
   `图{ STYLEREF "RF_一级标题" \\s \\* ARABIC }-{ SEQ 图 \\* ARABIC \\s 1 } xxx`，
   章号与序号都是域；书签只包住 SEQ 序号。篇/章两级结构或标题未自动编号时，
   章号退回固定值（可用 caption_chapter=literal 明确选择）。
3) **正文引用替换**：把正文里手打的"图2-1"换成
   `图1-{ REF 序号书签 \\h }`。
   序号随题注自动变；章号保留为套用时的章序（为兼容 WPS：实测在同段落
   出现 REF 域时，WPS 不重新应用 STYLEREF 的 `\\* ARABIC` 开关）。

都是实测出来的配方（见 SKILL.md 的实测章节），不是照文档猜的
------------------------------------------------------------------
* 一级标题要显示"第一章"、二级要显示"1.1" —— 单独一个列表做不到：
  实测二级 lvlText 里的 %1 会按**一级的 numFmt**渲染成"二.1"。
  解法是一级 numFmt=chineseCounting，二/三级加 `<w:isLgl/>`
  （Display All Levels Using Arabic Numerals）→ 实测得到 第二章 / 2.1 / 2.1.1。
* 题注里取"章号"不能用 `STYLEREF ... \\s`（得到"二"），
  必须加通用格式开关 `\\* ARABIC` → 实测得到"2"，于是题注是"图2-1"。
* 在标题里塞隐藏 SEQ 计数器**会污染目录**（目录条目里混进数字），已弃用。

安全底线
--------
改写段落文字是**破坏性**操作，因此只在段落"结构简单"时才动手：
段落里若含图片、文本框、换行符、既有域等，一律跳过并报出，
绝不把用户的图或域改坏。
"""
from __future__ import annotations

import copy
import re

from lxml import etree

from .ooxml import DocxPackage, StyleTable, q, para_text
from . import roles as R

XS = "{http://www.w3.org/XML/1998/namespace}space"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PR_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NUM_CT = ("application/vnd.openxmlformats-officedocument."
          "wordprocessingml.numbering+xml")

# 标题角色 -> 列表级别
HEADING_LEVELS = {
    R.ROLE_HEADING1: 0, R.ROLE_HEADING2: 1,
    R.ROLE_HEADING3: 2, R.ROLE_HEADING4: 3,
}

# 手打编号的清除规则（按角色）
STRIP_PATTERNS = {
    R.ROLE_HEADING1: re.compile(r"^\s*第\s*[一二三四五六七八九十百零〇\d]+\s*[章篇部分]\s*[、.．:：]?\s*"),
    R.ROLE_HEADING2: re.compile(
        r"^\s*(?:\d+\s*\.\s*\d+\s*[、.．:：]?|"
        r"第\s*[一二三四五六七八九十百零〇\d]+\s*节\s*[、.．:：]?|"
        r"[一二三四五六七八九十百零〇]+\s*[、.．])\s*"),
    R.ROLE_HEADING3: re.compile(
        r"^\s*(?:\d+\s*\.\s*\d+\s*\.\s*\d+\s*[、.．:：]?|"
        r"\d+\s*[、.．]|[一二三四五六七八九十百零〇]+\s*[、.．]|"
        r"[（(]\s*[一二三四五六七八九十百零〇]+\s*[)）])\s*"),
    R.ROLE_HEADING4: re.compile(
        r"^\s*(?:\d+\s*\.\s*\d+\s*\.\s*\d+\s*\.\s*\d+\s*[、.．:：]?|"
        r"[（(]\s*\d+\s*[)）]|[（(]\s*[一二三四五六七八九十百零〇]+\s*[)）]|"
        r"\d+\s*[、.．])\s*"),
}

# ------------------------------------------------------------------ 题注类别
# 中文技术报告里常见的题注形式。左边是"文档里写的词"，右边是"计数器名"。
# 计数器名相同的题注共用一条编号流水（附图并入图、附表并入表、影像并入照片）。
CAPTION_COUNTER = {
    "图": "图", "fig": "图", "fig.": "图", "figure": "图", "附图": "图",
    "表": "表", "tab": "表", "tab.": "表", "table": "表", "附表": "表",
    "照片": "照片", "影像": "照片", "photo": "照片",
}
# 计数器名 -> 结构角色
CAPTION_ROLE = {
    "图": R.ROLE_FIG_CAPTION,
    "表": R.ROLE_TAB_CAPTION,
    "照片": R.ROLE_PHOTO_CAPTION,
}
CAPTION_ROLES = tuple(CAPTION_ROLE.values())
# 所有题注词，按长度降序（保证"附图"先于"图"匹配）
CAPTION_WORDS = tuple(sorted(CAPTION_COUNTER.keys(), key=len, reverse=True))
_WORD_ALT = "|".join(re.escape(w) for w in CAPTION_WORDS)

# 题注编号模式：图2-1 / 表 2.1 / 照片3-1 / 附图1
# 注意**不要**把编号后面的空白吃进匹配 —— 实测踩坑：吃掉空格后重排出的题注
# 变成"图2-1议题讨论框架"，编号和题名粘在一起了。
RE_CAPTION = re.compile(r"^\s*(%s)\s*([0-9]+(?:\s*[-.－]\s*[0-9]+)*)" % _WORD_ALT, re.I)
# 正文里的引用：图2-1 / 表2-3 / 照片3-1
RE_REF = re.compile(r"(%s)\s*([0-9]+(?:\s*[-.－]\s*[0-9]+)*)" % _WORD_ALT, re.I)


def counter_of(word: str) -> str:
    """把文档里写的题注词映射到计数器名（附图->图、影像->照片）。"""
    w = (word or "").strip()
    return CAPTION_COUNTER.get(w) or CAPTION_COUNTER.get(w.lower()) or w


# ---------------------------------------------------------------- 通用 XML 工具

def _plain_run(r, allow_break: bool = False) -> bool:
    """
    run 里除了 rPr / t / tab 之外还有别的东西（图片/域/换行）就不算"简单"。

    **`w:tab` 要放行**：题注常写成 `图5-1<TAB>题目`，早期把它当成"结构复杂"
    而跳过，导致这类题注转不成域（实测：勘查设计报告里有 2 条因此漏掉）。

    **`allow_break=True` 时连 `w:br` 也放行**：只删改 `w:t` 里文字的场合
    （剥离标题手打编号）根本不会碰到换行符，拦它是误伤 —— 实测第五/六/七章的
    标题 run 里带着行内分页符（要到更靠后的分节步骤才清掉），因此这 3 段被判
    "结构复杂"跳过，手打编号留下来与自动编号叠在一起。
    """
    ok = (q("rPr"), q("t"), q("tab"))
    if allow_break:
        ok += (q("br"), q("lastRenderedPageBreak"))
    for ch in r:
        if ch.tag not in ok:
            return False
    return True


def para_text_x(p) -> str:
    """取段落可见文本，**把 `w:tab` 还原成制表符**（普通 para_text 会丢掉它）。"""
    out = []
    for node in p.iter():
        if node.tag == q("t"):
            out.append(node.text or "")
        elif node.tag == q("tab"):
            out.append("\t")
    return "".join(out)


# 这些子元素不影响文字重写，可以放行
NEUTRAL_TAGS = (q("bookmarkStart"), q("bookmarkEnd"), q("proofErr"),
                q("commentRangeStart"), q("commentRangeEnd"),
                q("permStart"), q("permEnd"))


def paragraph_is_plain(p, allow_break: bool = False) -> bool:
    """
    段落是否可以安全地重写文字。

    放行的是"与文字无关"的结构性标记——**书签是必须放行的**：
    实测踩坑，Word 会给每个标题加 `_Toc` 书签（供目录超链接定位），
    早期实现因此把所有标题都判成"结构复杂"而跳过，
    结果"删除手打编号 0 段"，自动编号和手打编号叠在一起。
    真正要拦的是图片、既有域、换行这类改了会坏的东西。
    """
    for ch in p:
        if ch.tag == q("pPr") or ch.tag in NEUTRAL_TAGS:
            continue
        if ch.tag == q("r"):
            if not _plain_run(ch, allow_break):
                return False
            continue
        return False
    return True


def read_runs(p) -> tuple:
    """返回 (完整文本, [(run元素, 起始下标, 结束下标)])。`w:tab` 还原成制表符。"""
    text, spans, pos = "", [], 0
    for ch in p:
        if ch.tag != q("r"):
            continue
        seg = ""
        for x in ch:
            if x.tag == q("t"):
                seg += x.text or ""
            elif x.tag == q("tab"):
                seg += "\t"
        spans.append((ch, pos, pos + len(seg)))
        text += seg
        pos += len(seg)
    return text, spans


def _base_rpr(p):
    for ch in p:
        if ch.tag == q("r"):
            rpr = ch.find(q("rPr"))
            if rpr is not None:
                return rpr
    return None


def make_run(text: str, rpr=None):
    """把文本做成一个 run；文本里的 `\\t` 会还原成 `w:tab`。"""
    r = etree.Element(q("r"))
    if rpr is not None:
        r.append(etree.fromstring(etree.tostring(rpr)))
    parts = (text or "").split("\t")
    for i, seg in enumerate(parts):
        if i:
            etree.SubElement(r, q("tab"))
        if seg:
            t = etree.SubElement(r, q("t"))
            t.set(XS, "preserve")
            t.text = seg
    return r


def make_field_runs(instr: str, cached: str = "1", lock: bool = False):
    """
    生成一个域的 XML。

    lock=True 时给 fldChar 加 `w:fldLock="1"` —— 域结果被锁定，
    `Fields.Update()` 会跳过它。**交叉引用必须锁**，原因见 number_captions
    里那段实测说明（WPS 会在引用位置重算嵌套 SEQ，导致引用错位）。
    """
    out = []
    r1 = etree.Element(q("r"))
    fc = etree.SubElement(r1, q("fldChar"))
    fc.set(q("fldCharType"), "begin")
    if lock:
        fc.set(q("fldLock"), "1")
    r2 = etree.Element(q("r"))
    it = etree.SubElement(r2, q("instrText")); it.set(XS, "preserve"); it.text = instr
    r3 = etree.Element(q("r")); etree.SubElement(r3, q("fldChar")).set(q("fldCharType"), "separate")
    r4 = etree.Element(q("r"))
    t = etree.SubElement(r4, q("t")); t.text = cached
    r5 = etree.Element(q("r")); etree.SubElement(r5, q("fldChar")).set(q("fldCharType"), "end")
    return [r1, r2, r3, r4, r5]


def rebuild_paragraph(p, pieces):
    """用 pieces（元素列表）替换段落里所有 run，保留 pPr。"""
    ppr = p.find(q("pPr"))
    for ch in list(p):
        if ch is not ppr:
            p.remove(ch)
    for el in pieces:
        p.append(el)


def caption_keep_nontext_mode(p):
    """题注段落含图片/换行但没有域时，判断能否只重写文字并保留非文字 run。

    返回 True 表示文字 run 连续、其它子节点在文字前后且安全；调用方再用
    rebuild_caption_keeping_nontext() 保留这些节点。
    """
    kinds = []
    for ch in p:
        if ch.tag == q("pPr"):
            continue
        if ch.tag in NEUTRAL_TAGS:
            kinds.append("neutral")
            continue
        if ch.tag != q("r"):
            return False
        _sub = [x.tag for x in ch if x.tag != q("rPr")]
        if not _sub:
            kinds.append("neutral")
            continue
        if all(x in (q("t"), q("tab")) for x in _sub):
            kinds.append("text")
            continue
        if all(x in (q("drawing"), q("pict"), q("object"), q("br"),
                     q("tab"), q("lastRenderedPageBreak")) for x in _sub):
            kinds.append("visual")
            continue
        return False
    _ti = [i for i, k in enumerate(kinds) if k == "text"]
    if not _ti:
        return False
    # 文字 run 必须连续（中间不能夹图片；书签等结构标记也不跨文字区）。
    if any(kinds[i] != "text" for i in range(_ti[0], _ti[-1] + 1)):
        return False
    return True


def rebuild_caption_keeping_nontext(p, pieces):
    """同 rebuild_paragraph，但保留位于文字前后的图片/换行/书签等非文字节点。"""
    children = [ch for ch in p if ch.tag != q("pPr")]
    kinds = []
    for ch in children:
        if ch.tag in NEUTRAL_TAGS:
            kinds.append("neutral")
        elif ch.tag == q("r") and all(
                x.tag in (q("t"), q("tab")) for x in ch if x.tag != q("rPr")):
            kinds.append("text")
        else:
            kinds.append("visual")
    _ti = [i for i, k in enumerate(kinds) if k == "text"]
    before = children[:_ti[0]]
    after = children[_ti[-1] + 1:]
    ppr = p.find(q("pPr"))
    for ch in list(p):
        if ch is not ppr:
            p.remove(ch)
    for el in before + pieces + after:
        p.append(el)


def _set_para_numpr(p, num_id: int, ilvl: int):
    """
    给段落写**直接** numPr —— 优先级高于样式上的编号，用于"篇"标题
    （样式绑的是章级第 1 级，篇要压成第 0 级）。
    """
    ppr = p.find(q("pPr"))
    if ppr is None:
        ppr = etree.Element(q("pPr"))
        p.insert(0, ppr)
    for old in ppr.findall(q("numPr")):
        ppr.remove(old)
    npr = etree.Element(q("numPr"))
    etree.SubElement(npr, q("ilvl")).set(q("val"), str(ilvl))
    etree.SubElement(npr, q("numId")).set(q("val"), str(num_id))
    # numPr 在 pPr 里要排在 pStyle 之后、spacing/ind/jc 之前
    idx = len(ppr)
    for i, ch in enumerate(ppr):
        if ch.tag in (q("spacing"), q("ind"), q("jc"), q("outlineLvl"),
                      q("rPr"), q("sectPr")):
            idx = i
            break
    ppr.insert(idx, npr)


def strip_prefix(p, n_chars: int):
    """从段落可见文本开头删掉 n 个字符（跨 run）。"""
    left = n_chars
    for r in list(p.findall(q("r"))):
        if left <= 0:
            break
        ts = r.findall(q("t"))
        for t in ts:
            s = t.text or ""
            if left >= len(s):
                left -= len(s)
                t.text = ""
            else:
                t.text = s[left:]
                left = 0
                break
        # run 空了就删掉（连同它的 rPr）
        if r.find(q("t")) is None or all((x.text or "") == "" for x in r.findall(q("t"))):
            p.remove(r)


# ---------------------------------------------------------------- 编号部件

def _max_id(root, tag: str) -> int:
    best = 0
    for el in root.findall(q(tag)):
        try:
            best = max(best, int(el.get(q("abstractNumId" if tag == "abstractNum" else "numId"))))
        except (TypeError, ValueError):
            pass
    return best


def ensure_numbering_root(pkg: DocxPackage):
    """
    拿到 numbering.xml 根节点；**文档没有这个部件时创建并登记**。

    实测踩坑：未排版的素材文档常常**整个丢掉 numbering.xml**（编号定义随之丢失），
    这时"从格式源补回列表编号"必须先把部件建起来，否则会静默什么都不做。
    """
    try:
        return pkg.xml("word/numbering.xml")
    except KeyError:
        root = etree.Element(q("numbering"), nsmap={"w": root_ns()})
        pkg.parts["word/numbering.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True)
        pkg.order.append("word/numbering.xml")
        pkg._xml["word/numbering.xml"] = root
        _register_numbering_part(pkg)
        return root


# rPr 子元素的 schema 顺序（写编号字符格式时按它排）
_LVL_RPR_ORDER = ("rFonts", "b", "bCs", "i", "iCs", "color", "spacing",
                  "w", "kern", "position", "sz", "szCs", "u")


def _lvl_rpr_from_style(style_el):
    """
    从**标题样式的 rPr** 造一份编号专用的字符格式。

    为什么要把字体/字号/加粗"写实"而不是留空继承（实测）：编号级别这一层的
    继承优先级各家实现不一致 —— 早先写死 `eastAsia="仿宋"` 时它盖过了标题样式，
    编号被渲染成仿宋；而完全留空同样不可靠（可能落到 docDefaults 上，字号就不对了）。
    直接把标题样式里的 rFonts/b/sz 抄下来，编号与标题必定一致。
    """
    rpr = etree.Element(q("rPr"))
    src = style_el.find(q("rPr")) if style_el is not None else None
    have = {}
    for tag in _LVL_RPR_ORDER:
        el = src.find(q(tag)) if src is not None else None
        if el is not None:
            have[tag] = copy.deepcopy(el)
    # 加粗/斜体没声明就显式写 0 —— 否则编号可能被渲染成加粗、而标题不加粗
    for tag in ("b", "bCs"):
        if tag not in have:
            el = etree.Element(q(tag))
            el.set(q("val"), "0")
            have[tag] = el
    for tag in _LVL_RPR_ORDER:
        if tag in have:
            rpr.append(have[tag])
    return rpr


def sync_level_rpr_from_style(pkg: DocxPackage, num_id, ilvl, style_el) -> bool:
    """
    把"标题段落上已有的自动编号"那一级的字符格式，同步成标题样式的字符格式。

    为什么必须做（实测反馈）
    ------------------------
    标题段落常自带自动编号（numPr）。编号字符的字体/字号由
    `numbering.xml` 的 `abstractNum/lvl/rPr` 决定，而它的优先级
    **高于段落样式** —— 只把段落套上 RF_一级标题（黑体二号）是不够的：
    编号级别里往往没写 `eastAsia` / `sz`（源文档那一套），于是「第一章」
    和后面的标题呈现两种字体/字号，用户一眼就能看出来。

    做法：按段落 numPr 的 numId → abstractNumId → 对应 ilvl，
    把该级的 rPr 换成标题样式的 rPr（复用 `_lvl_rpr_from_style`）。
    """
    try:
        root = pkg.xml("word/numbering.xml")
    except KeyError:
        return False

    aid = None
    for num in root.findall(q("num")):
        if (num.get(q("numId")) or "") == str(num_id):
            a = num.find(q("abstractNumId"))
            aid = a.get(q("val")) if a is not None else None
            break
    if aid is None:
        return False

    abstract = None
    for an in root.findall(q("abstractNum")):
        if (an.get(q("abstractNumId")) or "") == str(aid):
            abstract = an
            break
    if abstract is None:
        return False

    lvl = None
    for lv in abstract.findall(q("lvl")):
        if (lv.get(q("ilvl")) or "0") == str(ilvl):
            lvl = lv
            break
    if lvl is None:
        return False

    old = lvl.find(q("rPr"))
    if old is not None:
        lvl.remove(old)
    # rPr 是 CT_Lvl 的最后一个子元素，直接 append 位置就对
    lvl.append(_lvl_rpr_from_style(style_el))
    pkg.mark_dirty("word/numbering.xml")
    return True


def ensure_numbering_part(pkg: DocxPackage, levels: list, style_font=None,
                          level_rprs: list = None):
    """
    往 numbering.xml **追加**一个新的多级列表（绝不替换整个部件）。

    为什么强调"追加"：实测踩坑 —— 早期实验直接重写了 numbering.xml，
    结果原文档里所有已有的列表引用全部失效，正文被错误地套上新编号。
    """
    root = ensure_numbering_root(pkg)

    aid = _max_id(root, "abstractNum") + 1
    abstract = etree.SubElement(root, q("abstractNum"))
    abstract.set(q("abstractNumId"), str(aid))
    # 注意：numbering.xml 里 abstractNum 必须排在 num 前面，但追加时若已有 num
    # 会被放到后面 —— Word 容忍，WPS 实测也正常。为稳妥起见做一次重排。
    for ilvl, _entry in enumerate(levels):
        if len(_entry) >= 4:
            fmt, txt, islgl, _suff = _entry[:4]
        else:
            fmt, txt, islgl = _entry[:3]
            _suff = "space"
        lv = etree.SubElement(abstract, q("lvl"))
        lv.set(q("ilvl"), str(ilvl))
        etree.SubElement(lv, q("start")).set(q("val"), "1")
        etree.SubElement(lv, q("numFmt")).set(q("val"), fmt)
        # 子元素顺序必须按 schema（CT_Lvl）：
        #   start, numFmt, lvlRestart, pStyle, isLgl, suff, lvlText, lvlJc, pPr, rPr
        if islgl:
            etree.SubElement(lv, q("isLgl"))
        # **编号与标题文字之间用空格，不用制表符**（默认是 tab，会顶到很远）。
        etree.SubElement(lv, q("suff")).set(q("val"), _suff or "space")
        etree.SubElement(lv, q("lvlText")).set(q("val"), txt)
        etree.SubElement(lv, q("lvlJc")).set(q("val"), "left")
        ppr = etree.SubElement(lv, q("pPr"))
        ind = etree.SubElement(ppr, q("ind"))
        ind.set(q("firstLine"), "0"); ind.set(q("left"), "0")
        # 编号的字符格式：**优先显式抄标题样式**（level_rprs），这样字体/字号/
        # 加粗与标题一定一致。实测踩坑：早先写死 `eastAsia="仿宋"`，编号级别这一层
        # 盖过了标题样式，于是「第一章」的编号用仿宋渲染、标题正文却是宋体 ——
        # 用户一眼就看出"编号的字体和大小与标题不一致"。
        _lrpr = level_rprs[ilvl] if (level_rprs and ilvl < len(level_rprs)) else None
        if _lrpr is not None:
            lv.append(copy.deepcopy(_lrpr))
        elif style_font:
            rpr = etree.SubElement(lv, q("rPr"))
            rf = etree.SubElement(rpr, q("rFonts"))
            rf.set(q("eastAsia"), style_font)
            rf.set(q("ascii"), "Times New Roman")

    nid = _max_id(root, "num") + 1
    num = etree.SubElement(root, q("num"))
    num.set(q("numId"), str(nid))
    etree.SubElement(num, q("abstractNumId")).set(q("val"), str(aid))

    _reorder_numbering(root)
    pkg.mark_dirty("word/numbering.xml")
    return nid, aid


def root_ns():
    return "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _reorder_numbering(root):
    """把 abstractNum 全部移到 num 之前（schema 要求）。"""
    abs_els = [e for e in root if e.tag == q("abstractNum")]
    num_els = [e for e in root if e.tag == q("num")]
    for e in abs_els + num_els:
        root.remove(e)
    for e in abs_els:
        root.append(e)
    for e in num_els:
        root.append(e)


def _register_numbering_part(pkg: DocxPackage):
    try:
        ct = pkg.xml("[Content_Types].xml")
    except KeyError:
        return
    if not any(o.get("PartName") == "/word/numbering.xml"
               for o in ct.findall("{%s}Override" % CT_NS)):
        o = etree.SubElement(ct, "{%s}Override" % CT_NS)
        o.set("PartName", "/word/numbering.xml")
        o.set("ContentType", NUM_CT)
    pkg.mark_dirty("[Content_Types].xml")
    try:
        rels = pkg.xml("word/_rels/document.xml.rels")
    except KeyError:
        return
    if not any(r.get("Type", "").endswith("/numbering")
               for r in rels.findall("{%s}Relationship" % PR_NS)):
        ids = [r.get("Id") for r in rels.findall("{%s}Relationship" % PR_NS)]
        n = 1
        while ("rId%d" % n) in ids:
            n += 1
        r = etree.SubElement(rels, "{%s}Relationship" % PR_NS)
        r.set("Id", "rId%d" % n)
        r.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering")
        r.set("Target", "numbering.xml")
    pkg.mark_dirty("word/_rels/document.xml.rels")


# ---------------------------------------------------------------- 标题自动编号

DEFAULT_LEVELS = [
    ("chineseCounting", "第%1章", False),
    ("decimal", "%1.%2", True),
    ("decimal", "%1.%2.%3", True),
    ("decimal", "%1.%2.%3.%4", True),
]

# 「篇 / 章」两级结构专用档位（勘查设计、可研这类报告）。
#
# 为什么单独一档（实测）：这类报告里「篇」和「章」**都被归到「一级标题」角色**
# （勘查设计报告 12 段一级标题 = 2 篇 + 10 章）。按角色直接绑编号，会把
# 「第一篇  勘查部分」也变成「第一章  勘查部分」。
# 所以篇/章必须分成两级：
#   0 = 篇   第%1篇            中文数字
#   1 = 章   第%2章            中文数字；默认 lvlRestart 让它在每篇开头
#                              **重新从"第一章"起**（第一篇一~七章、第二篇一~三章）
#   2 = 节   %2.%3  + isLgl    isLgl 把"引用的上级编号"强制成阿拉伯数字，
#                              这样章显示「第二章」而节显示「2.1」
#   3 = 小节 %2.%3.%4          1.1.1
LEVELS_PART = [
    ("chineseCounting", "第%1篇", False),
    ("chineseCounting", "第%2章", False),
    ("decimal", "%2.%3", True),
    ("decimal", "%2.%3.%4", True),
    ("decimal", "%2.%3.%4.%5", True),
]


def number_headings(pkg: DocxPackage, styles_root, role_style: dict,
                    nodes: list, levels: list = None, scope_from: int = 0,
                    part_aware: bool = None,
                    strip_patterns: dict = None) -> dict:
    """
    给标题样式绑上多级列表编号，并删掉正文里手打的编号。

    返回统计：{role: {"ilvl":.., "numId":.., "stripped":n}}

    `part_aware`：文档是不是"篇/章两级"结构。None = 自动判断（只要出现
    "第X篇/第X部分"形式的标题就算）。这时**篇占编号第 0 级、章占第 1 级**，
    其余角色整体后移一位；**大纲级别不受影响**，仍按角色给（目录靠它收集），
    所以目录的层级不会有任何变化。
    """
    if part_aware is None:
        part_aware = any(
            R.is_part_heading(n.text) for n in nodes
            if n.index >= scope_from and n.kind == "p"
            and n.role == R.ROLE_HEADING1)
    if levels is None:
        levels = LEVELS_PART if part_aware else DEFAULT_LEVELS
    offset = 1 if part_aware else 0
    used = [HEADING_LEVELS[r] for r in role_style if r in HEADING_LEVELS]
    if not used:
        return {}
    maxlvl = max(used) + offset
    levels = list(levels)
    while len(levels) <= maxlvl:          # 兜底：角色比档位多时按同样规律续写
        n = len(levels) + 1
        levels.append(("decimal",
                       ".".join("%%%d" % i for i in range(2, n + 1)), True))
    # 每个编号级别对应哪个标题角色：篇(0) 与章(1) 都用「一级标题」，
    # 其余按角色的大纲级别 + offset 顺推。
    _role_of_lvl = {}
    for _r, _l in HEADING_LEVELS.items():
        _role_of_lvl[_l + offset] = _r
    if part_aware:
        _role_of_lvl[0] = R.ROLE_HEADING1
    _lvl_rprs = []
    for _i in range(maxlvl + 1):
        _r = _role_of_lvl.get(_i)
        _info = role_style.get(_r) if _r else None
        _st = None
        if _info:
            for _s in styles_root.findall(q("style")):
                if _s.get(q("styleId")) == _info["style_id"]:
                    _st = _s
                    break
        _lvl_rprs.append(_lvl_rpr_from_style(_st) if _st is not None else None)
    num_id, aid = ensure_numbering_part(pkg, levels[:maxlvl + 1],
                                        level_rprs=_lvl_rprs)

    stats = {}
    # 1) 样式上绑编号 + 强制大纲级别（TOC \o "1-3" 靠它收集标题）
    for role, info in role_style.items():
        if role not in HEADING_LEVELS:
            continue
        olvl = HEADING_LEVELS[role]        # 大纲级别：始终按角色（目录靠它收集）
        ilvl = olvl + offset               # 编号级别：篇/章分开后整体后移
        sid = info["style_id"]
        st = None
        for s in styles_root.findall(q("style")):
            if s.get(q("styleId")) == sid:
                st = s
                break
        if st is None:
            continue
        ppr = st.find(q("pPr"))
        if ppr is None:
            ppr = etree.SubElement(st, q("pPr"))
        for old in ppr.findall(q("numPr")):
            ppr.remove(old)
        npr = etree.Element(q("numPr"))
        etree.SubElement(npr, q("ilvl")).set(q("val"), str(ilvl))
        etree.SubElement(npr, q("numId")).set(q("val"), str(num_id))
        ppr.insert(0, npr)
        for old in ppr.findall(q("outlineLvl")):
            ppr.remove(old)
        ppr.append(etree.Element(q("outlineLvl")))
        ppr.find(q("outlineLvl")).set(q("val"), str(olvl))
        stats[role] = {"ilvl": ilvl, "numId": num_id, "outline_lvl": olvl,
                       "stripped": 0, "skipped": 0, "parts": 0}

    # 2) 删掉正文里手打的编号
    for n in nodes:
        if n.index < scope_from or n.kind != "p":
            continue
        role = n.role
        if role not in stats:
            continue
        _pats = (strip_patterns or STRIP_PATTERNS).get(role)
        if _pats is None:
            continue
        if not isinstance(_pats, (list, tuple)):
            _pats = [_pats]
        _pats = [re.compile(x) if isinstance(x, str) else x
                 for x in _pats if x is not None]
        p = n.elem
        if role == R.ROLE_HEADING1 and R.is_front_heading(n.text):
            # 「前言/序言」是一级标题（样式给标题格式），但不参与章号编号；
            # 段落级 numId=0 覆盖样式上的多级列表编号。
            _set_para_numpr(p, 0, 0)
            stats[role]["front"] = stats[role].get("front", 0) + 1
            continue
        if not paragraph_is_plain(p, allow_break=True):
            stats[role]["skipped"] += 1
            continue
        # 段落自带的 numPr 会盖过样式上的编号 —— 必须先摘掉，样式编号才生效
        ppr = p.find(q("pPr"))
        if ppr is not None:
            for old in ppr.findall(q("numPr")):
                ppr.remove(old)
        text = para_text_x(p)
        m = None
        for _pat in _pats:
            m = _pat.match(text)
            if m:
                break
        if not m:
            continue
        is_part = (part_aware and role == R.ROLE_HEADING1
                   and R.is_part_heading(text))
        strip_prefix(p, m.end())
        if is_part:
            # 篇要占编号的**第 0 级**：样式上绑的是第 1 级（章），
            # 用段落级 numPr 覆盖它（段落级优先于样式）。
            _set_para_numpr(p, num_id, 0)
            stats[role]["parts"] += 1
        stats[role]["stripped"] += 1
    pkg.mark_dirty("word/styles.xml")
    pkg.mark_dirty("word/document.xml")
    return stats


# ---------------------------------------------------------------- 题注与引用

def _norm_num(s: str) -> str:
    return re.sub(r"\s", "", s).replace("－", "-").replace(".", "-")


def _sep_of(raw: str) -> str:
    """取题注编号里"章号与序号之间的分隔符"（源文档里 `表1.1` 和 `图2-1` 混用）。"""
    s = re.sub(r"\s", "", raw or "").replace("－", "-")
    for ch in s:
        if ch in ".-":
            return ch
    return "-"


def _chapter_heading_rule(all_paras, scope_from):
    """
    判断"章号"该怎么数。

    勘查设计类报告是**篇/章两级**、且每篇内章号重新开始（第一篇第一~七章，
    第二篇第一~三章）。如果只按"一级标题"计数，第二篇的题注会算成第 8 章。
    所以：文档里只要存在"第X章"形式的标题，就**只数这些**，"篇/部分"不计。
    """
    heads = [it for it in all_paras
             if it.index >= scope_from and it.role == R.ROLE_HEADING1]
    if any(R.is_chapter_heading(it.text) for it in heads):
        return lambda it: R.is_chapter_heading(it.text)
    return lambda it: True


def number_captions(pkg: DocxPackage, all_paras: list,
                    heading_style_name: str = "", scope_from: int = 0,
                    bookmark_base: int = 90000, chapter_field: bool = True,
                    part_aware: bool = False, scheme: dict = None,
                    prefix_fields: list = None,
                    heading_style_names: dict = None) -> dict:
    """
    把题注改写成自动编号域，并替换正文交叉引用。

    编号方案来自模板识别（numbering.detect_caption_numbering）：
      * level=2 + sep="-"：图2.1-1（二级标题 2.1 + 序号 1）
      * level=2 + sep="."：图3.1.1（二级标题 3.1 + 序号 1，点连接）
      * level=1 + sep="-"：图2-1（章编号 + 序号）

    题注前缀（章/节编号）在标题已自动编号时用 STYLEREF 域；前缀的组成由
    prefix_fields 给出（每个字段对应一个标题样式，段落内用 "." 连接）。
    书签只包住 SEQ 序号；正文引用用“标签+题注前缀+REF 序号书签”，
    不在 REF 所在段落使用 STYLEREF（WPS 在该上下文中不应用 \\* ARABIC）。
    """
    scheme = scheme or {}
    try:
        level = max(1, min(4, int(scheme.get("level") or 1)))
    except (TypeError, ValueError):
        level = 1
    try:
        reset_level = max(1, min(9, int(scheme.get("reset_level") or level)))
    except (TypeError, ValueError):
        reset_level = level
    sep_scheme = scheme.get("sep") if scheme.get("source") == "template" else None
    if part_aware:
        # 篇/章两级结构暂不支持按章节路径的题注前缀；沿用按章编号的兼容路径。
        level = 1
        reset_level = 1
        prefix_fields = None
    if not chapter_field:
        prefix_fields = None
    if (prefix_fields is None and chapter_field and heading_style_name
            and not scheme):
        prefix_fields = [{"style": heading_style_name, "kind": "path",
                          "upto": 1}]
    use_fields = bool(prefix_fields)
    result = {
        "captions": [], "refs": [], "skipped": [],
        "chapter_field": use_fields,
        "part_aware": bool(part_aware),
        "caption_level": level,
        "separator": sep_scheme,
        "reset_level": reset_level,
    }

    # ---- 书签 ID/名称去重 ----
    bookmark_of = {}
    seq_in_context = {}
    used_ids = set()
    used_names = set()
    max_id = bookmark_base - 1
    for _bs in pkg.body.iter(q("bookmarkStart")):
        _i = _bs.get(q("id"))
        _n = _bs.get(q("name"))
        if _i:
            used_ids.add(str(_i))
            try:
                max_id = max(max_id, int(_i))
            except (TypeError, ValueError):
                pass
        if _n:
            used_names.add(_n)
    bm_id = max_id

    def _iter_context():
        counts = [0, 0, 0, 0]
        chapter = 0
        part = 0
        for n in all_paras:
            if n.index < scope_from:
                continue
            role = n.role
            if role == R.ROLE_HEADING1:
                if R.is_front_heading(n.text or ""):
                    pass          # 前言等前置标题不参与章号计数
                elif part_aware:
                    if R.is_part_heading(n.text or ""):
                        part += 1
                    else:
                        chapter += 1
                else:
                    counts[0] += 1
                    counts[1] = counts[2] = counts[3] = 0
            elif role == R.ROLE_HEADING2:
                counts[1] += 1
                counts[2] = counts[3] = 0
            elif role == R.ROLE_HEADING3:
                counts[2] += 1
                counts[3] = 0
            elif role == R.ROLE_HEADING4:
                counts[3] += 1
            if part_aware:
                prefix = str(chapter)
            else:
                prefix = ".".join(str(counts[i]) for i in range(level))
            yield n, prefix, chapter, part, counts

    # ---- 1) 题注 ----
    for n, prefix, chapter, part, counts in _iter_context():
        if n.role not in CAPTION_ROLES:
            continue
        if (part_aware and chapter == 0) or (
                not part_aware and any(counts[i] == 0 for i in range(level))):
            result["skipped"].append({"text": (n.text or "")[:40],
                                      "why": "题注之前没有对应的上级标题"})
            continue
        p = n.elem
        text = para_text_x(p)
        m = RE_CAPTION.match(text)
        if not m:
            result["skipped"].append({"text": text[:40], "why": "题注编号无法识别"})
            continue
        _keep_nontext = False
        if not paragraph_is_plain(p):
            if caption_keep_nontext_mode(p):
                _keep_nontext = True
            else:
                result["skipped"].append({"text": text[:40],
                                          "why": "段落含域/复杂结构，未改写"})
                continue
        label = m.group(1)
        kind = counter_of(label)
        orig_no = _norm_num(m.group(2))
        sep = sep_scheme or _sep_of(m.group(2))
        rest = text[m.end():]
        while True:
            bm_id += 1
            bm_name = "_Ref%d" % bm_id
            if str(bm_id) not in used_ids and bm_name not in used_names:
                break
        used_ids.add(str(bm_id))
        used_names.add(bm_name)
        _ck = (kind, prefix, part)
        seq_in_context[_ck] = seq_in_context.get(_ck, 0) + 1
        seq = seq_in_context[_ck]
        rpr = _base_rpr(p)
        bs = etree.Element(q("bookmarkStart"))
        bs.set(q("id"), str(bm_id)); bs.set(q("name"), bm_name)
        be = etree.Element(q("bookmarkEnd")); be.set(q("id"), str(bm_id))
        pieces = [make_run(label, rpr)]
        if use_fields:
            for _j, pf in enumerate(prefix_fields):
                if _j:
                    pieces.append(make_run(".", rpr))
                style = pf.get("style")
                upto = max(1, min(4, int(pf.get("upto") or 1)))
                if pf.get("kind") == "path":
                    cached = ".".join(str(counts[i]) for i in range(upto))
                else:
                    cached = str(counts[upto - 1])
                # 实测（WPS）：STYLEREF 作用在多级标题的二级/三级样式时，
                # 加 \* ARABIC 反而只返回顶层章号（1.1→1）；不加该开关才返回
                # 完整路径 "1.1"。默认 H2~H4 的 lvlText 已是纯阿拉伯路径，
                # 所以 upto>1 的路径型字段不加 \* ARABIC；章号（upto=1，
                # 中文「第一章」）仍需 \* ARABIC 转成 "1"。
                _instr = ' STYLEREF "%s" \\s ' % style
                if pf.get("kind") != "path" or upto <= 1:
                    _instr += '\\* ARABIC '
                pieces += make_field_runs(_instr, cached)
            pieces.append(make_run(sep, rpr))
        else:
            pieces.append(make_run(prefix + sep, rpr))
        pieces.append(bs)
        pieces += make_field_runs(
            " SEQ %s \\* ARABIC \\s %d " % (kind, reset_level), str(seq))
        pieces.append(be)
        if rest:
            pieces.append(make_run(rest, rpr))
        if _keep_nontext:
            rebuild_caption_keeping_nontext(p, pieces)
        else:
            rebuild_paragraph(p, pieces)

        bookmark_of[(kind, orig_no, part)] = (bm_name, prefix, seq, sep)
        result["captions"].append({
            "kind": kind, "label": label, "orig_no": orig_no,
            "bookmark": bm_name, "chapter": chapter, "prefix": prefix,
            "part": part, "seq": seq, "sep": sep, "text": text[:44],
        })

    # ---- 2) 正文引用 ----
    skip_roles = (CAPTION_ROLES + (
        R.ROLE_TOC_ENTRY, R.ROLE_TOC_TITLE,
        R.ROLE_FIG_LIST_TITLE, R.ROLE_FIG_LIST_ENTRY,
        R.ROLE_TAB_LIST_TITLE, R.ROLE_TAB_LIST_ENTRY,
        R.ROLE_FORMULA, R.ROLE_ATTACH, R.ROLE_APPENDIX,
        R.ROLE_COVER_TITLE, R.ROLE_COVER_SUB))
    for n, prefix, chapter, part, counts in _iter_context():
        if n.role in skip_roles:
            continue
        if not (n.text or "").strip():
            continue
        p = n.elem
        text = para_text_x(p)
        hits = []
        unmatched = []
        for m in RE_REF.finditer(text):
            kind = counter_of(m.group(1))
            key = (kind, _norm_num(m.group(2)), part)
            if key not in bookmark_of:
                unmatched.append(m.group(0))
                continue
            bm, cap_prefix, cap_seq, cap_sep = bookmark_of[key]
            hits.append((m.start(), m.end(), m.group(0), bm, cap_seq,
                         cap_prefix, cap_sep, m.group(1)))
        if unmatched:
            result.setdefault("unmatched", []).append(
                {"text": text[:40], "refs": unmatched})
        if not hits:
            continue
        if not paragraph_is_plain(p):
            result["skipped"].append({"text": text[:40],
                                      "why": "段落含图片/域，引用未改写"})
            continue
        rpr = _base_rpr(p)
        pieces, cursor = [], 0
        for s, e, orig, bm, cap_seq, cap_prefix, cap_sep, ref_label in hits:
            if s > cursor:
                pieces.append(make_run(text[cursor:s], rpr))
            pieces.append(make_run("%s%s%s" % (ref_label, cap_prefix, cap_sep),
                                   rpr))
            pieces += make_field_runs(" REF %s \\h " % bm, str(cap_seq))
            result["refs"].append({
                "para": text[:30], "ref": orig, "bookmark": bm,
                "prefix": cap_prefix, "rendered": orig,
            })
            cursor = e
        if cursor < len(text):
            pieces.append(make_run(text[cursor:], rpr))
        rebuild_paragraph(p, pieces)

    pkg.mark_dirty("word/document.xml")
    return result


def _toc_entry_style_ids(root) -> set:
    """目录**条目**用的样式 id（排除"目录标题"本身）。

    除了 `toc N` / `手动目录 N`，还要含 **`table of figures`**（图目录/表目录用的
    标准样式）—— 它们同样是"目录"，格式也必须原样保留。
    """
    ids = set()
    for s in root.findall(q("style")):
        if s.get(q("type")) not in (None, "paragraph"):
            continue
        nm = s.find(q("name"))
        name = ((nm.get(q("val")) if nm is not None else "") or "")
        low = name.lower()
        is_title = low in ("toc heading", "toc 标题") or name in ("目录标题", "目  录")
        if is_title:
            continue
        if (low.startswith("toc") or "手动目录" in name
                or "table of figures" in low
                or "图目录" in name or "表目录" in name):
            ids.add(s.get(q("styleId")))
    return ids


def _toc_name_of_id(root) -> dict:
    """styleId -> 样式名。

    ⚠️ 原型必须按**样式名**做键，不能按 styleId：WPS 保存文档时会**重排样式 ID**
    （实测 `toc 1` 从 19 变成 10、`RF_正文` 从 RF7 变成 100）。按 ID 存的话，
    刷新后一取就取不到，写回 0 段 —— 这正是第一版 restore 静默失效的原因。
    """
    out = {}
    for s in root.findall(q("style")):
        nm = s.find(q("name"))
        out[s.get(q("styleId"))] = ((nm.get(q("val")) if nm is not None else "") or "")
    return out


def _toc_proto_of(p):
    """抓一个目录条目的"直接格式原型"：pPr 直接子元素 + 首个 run 的 rPr。"""
    ppr = p.find(q("pPr"))
    kids = []
    if ppr is not None:
        for c in ppr:
            if c.tag in (q("pStyle"), q("sectPr"), q("pPrChange")):
                continue
            kids.append(copy.deepcopy(c))
    rpr = None
    for r in p.iter(q("r")):
        e = r.find(q("rPr"))
        if e is not None:
            rpr = copy.deepcopy(e)
            break
    return {"ppr": kids, "rpr": rpr}


def snapshot_toc_format(pkg: DocxPackage) -> dict:
    """
    **刷新目录之前**，把目录条目的直接格式按"样式名 → 原型"记下来。

    为什么要"记下来再写回去"（这是本功能第二次修正，前面那次是错的）
    ------------------------------------------------------------------
    "目录格式总是不对"的实测根因：**目录的格式并不都在 toc 样式里**。

    * 集团模板（技术报告模板1.docx）：制表位写在 `toc 1` 样式里；
    * 真实报告（地灾报告.converted.docx）：`toc 1/2/3` 样式里**只有缩进**，
      制表位 / 字体 / 字号 / 行距 **全在段落的直接格式里**：
          [70] toc 1  直接 pPr = tabs, spacing, rPr
          每个 run 还带 rFonts/sz/szCs 的直接 rPr

    而 WPS 重建目录时会把条目段落的直接格式**整片清掉**（换成它自己的
    `right/dot/8306` + 三个 `clear`）。所以：

    * 早先那版"清掉目录条目的直接制表位"对模板是对的，对真实报告却是**帮倒忙** ——
      直接制表位是这份报告目录唯一的制表位来源，清掉之后页码不再右对齐、
      引导点也没了。

    正确做法是"原样保留"这个口径的直接翻译：**刷新前把每个级的直接格式存下来，
    刷新后原样写回去**。样式里有制表位的（模板）原型里就没有 tabs，写回去仍然是
    "没有直接制表位"，自然会用到样式里的定义；直接格式里有制表位的（真实报告）
    则被完整还原。两种情况都对。
    """
    root = pkg.styles_root
    ids = _toc_entry_style_ids(root)
    namemap = _toc_name_of_id(root)
    proto: dict = {}
    body = pkg.body
    if body is None or not ids:
        return proto

    # 挑原型时必须避开"目录标题"。实测：真实报告里的「目  录」标题**也挂 toc 1 样式**
    # （只是加了直接格式 jc=center + 加粗），如果拿它当 toc 1 的原型，一级条目就会
    # 被写成居中 + 加粗 —— 目录又不对了。
    _TITLE_TEXTS = {"目录", "目次", "contents"}

    def _skip(p) -> bool:
        t = "".join(x.text or "" for x in p.iter(q("t")))
        return (t.strip().replace(" ", "").replace("\u3000", "").lower()
                in _TITLE_TEXTS)

    # 两轮：第一轮只认"带制表符的真正条目"（最可靠）；第二轮把第一轮没覆盖到的
    # 样式（例如空条目用的 toc 6）补上，避免漏掉整级。
    for require_tab in (True, False):
        for p in body.iter(q("p")):
            ppr = p.find(q("pPr"))
            ps = ppr.find(q("pStyle")) if ppr is not None else None
            sid = ps.get(q("val")) if ps is not None else None
            if sid not in ids:
                continue
            name = namemap.get(sid) or sid
            if name in proto or _skip(p):
                continue
            if require_tab and not any(True for _ in p.iter(q("tab"))):
                continue
            proto[name] = _toc_proto_of(p)
    return proto


def restore_toc_format(pkg: DocxPackage, proto: dict) -> dict:
    """
    **刷新目录之后**，把 `snapshot_toc_format` 记下的直接格式写回目录条目。

    按**样式名**匹配（WPS 会重排 styleId，按 ID 匹配会全部落空）。
    """
    if not proto:
        return {"paragraphs": 0}
    from . import writer as _W
    root = pkg.styles_root
    ids = _toc_entry_style_ids(root)
    namemap = _toc_name_of_id(root)
    body = pkg.body
    if body is None:
        return {"paragraphs": 0}

    n = 0
    for p in body.iter(q("p")):
        ppr = p.find(q("pPr"))
        ps = ppr.find(q("pStyle")) if ppr is not None else None
        sid = ps.get(q("val")) if ps is not None else None
        if sid not in ids:
            continue
        snap = proto.get(namemap.get(sid) or sid)
        if snap is None:
            continue
        if ppr is None:
            ppr = etree.Element(q("pPr"))
            p.insert(0, ppr)
        # 保留 pStyle / sectPr，其余直接格式一律按原型重写
        for c in list(ppr):
            if c.tag in (q("pStyle"), q("sectPr"), q("pPrChange")):
                continue
            ppr.remove(c)
        for c in snap["ppr"]:
            ppr.append(copy.deepcopy(c))
        _W._order_ppr(ppr)
        # run 的直接字符格式：按原型统一（同一行的文字与页码本来就是同一套格式）
        if snap["rpr"] is not None:
            for r in p.iter(q("r")):
                old = r.find(q("rPr"))
                if old is not None:
                    r.remove(old)
                r.insert(0, copy.deepcopy(snap["rpr"]))
        n += 1

    if n:
        pkg.mark_dirty("word/document.xml")
    return {"paragraphs": n}


def finalize_after_refresh(path: str, spec: dict = None,
                           toc_indent_chars: float = 2.0,
                           sync_toc: bool = True,
                           toc_snapshot: dict = None) -> dict:
    """
    刷新域之后收尾：

    1) **重新刷一遍目录样式定义** —— 实测 WPS 在更新目录时会把
       `toc 1/2/3` 的样式改回它自己的默认值（未被使用的 `toc 6` 反而保留），
       所以必须在刷新之后再写一次，交付文件里的样式才是一致的。
       `sync_toc=False` 时跳过这一步 —— 用户要求"目录格式原样不动"，那就
       连样式定义也不要碰。
    2) 关掉 `updateFields`：交叉引用按文档顺序求值，**写在题注之前**的引用
       要比题注晚一轮才算对；打开文档时若自动更新一轮，引用会停在上一轮的值。
       我们已经在刷新阶段连做多轮，这里关掉自动更新即可。
    """
    from . import writer as _W
    pkg = DocxPackage(path)
    if spec and sync_toc:
        try:
            _W.sync_toc_styles(pkg.styles_root, spec, indent_chars=toc_indent_chars)
        except Exception:
            pass
    # 3) **引用格式收尾**：REF 域的结果会沿用题注（五号加粗）的格式，
    #    必须在域刷新**之后**再抹一遍，正文里的引用才是正文格式。
    refs = normalize_refs(pkg)
    # 4) WPS 重建目录时会**清掉条目段落的直接格式**（换成它自己的制表位），
    #    而真实报告的目录制表位/字体/字号本来就写在直接格式里 —— 所以这里把
    #    刷新前存下的原型**原样写回去**，目录才与模板/原报告一致。
    toc_restored = restore_toc_format(pkg, toc_snapshot or {})
    set_update_fields(pkg, False)
    pkg.save(path)
    return {"ok": True, "refs": refs, "toc_restored": toc_restored}


# ---------------------------------------------------------------- 引用格式

# 交叉引用结果里**不该保留**的直接字符格式。
# 原因：REF 域的结果会沿用被引用书签里的格式，而书签套在**题注**上
# （题注是"五号、加粗"），于是正文里引用的「照片4-6」跟着变成加粗。
_REF_STRIP_RPR = (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "color", "spacing", "w", "kern", "position", "sz", "szCs",
    "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
)

_CHARFORMAT_RE = re.compile(r"\\\*\s*CHARFORMAT", re.I)


def _ref_code_text(code_els) -> str:
    return "".join(t.text or "" for t in code_els)


def _is_ref_field(code_els) -> bool:
    s = _ref_code_text(code_els).strip()
    return s.startswith("REF") or s.startswith("ref")


def _clean_ref(code_els, result_runs) -> bool:
    """把一条 REF 域规范成"结果跟随所在段落格式"。返回是否改动过。"""
    changed = False
    # ① 域代码补 `\* CHARFORMAT`：规定结果取**所在位置**的字符格式，
    #    这样以后再按 F9 更新，也不会又变回题注的加粗格式。
    if not _CHARFORMAT_RE.search(_ref_code_text(code_els)):
        for t in code_els:
            if (t.text or "").strip():
                t.text = (t.text or "").rstrip() + " \\* CHARFORMAT "
                changed = True
                break
    # ② 抹掉结果 run 上的直接字符格式 —— 让它继承所在段落的样式
    for r in result_runs:
        rpr = r.find(q("rPr"))
        if rpr is None:
            continue
        for tag in _REF_STRIP_RPR:
            for el in rpr.findall(q(tag)):
                rpr.remove(el)
                changed = True
    return changed


def normalize_refs(pkg: DocxPackage) -> dict:
    """
    把正文里所有 REF 交叉引用的**结果**规范成"跟随所在段落的格式"。

    背景（实测）
    ------------
    REF 域的结果会**沿用被引用书签里的格式**。书签套在题注上，而题注是
    "五号、加粗"，于是正文里引用的「照片4-6」变成了**加粗**，与正文
    （小四、宋体、不加粗）不一致。

    勘查设计报告实测：27 处引用里 26 处被 WPS 的域更新"顺手"规范成了正文格式，
    唯独 `_Ref90018`（照片4-6）漏网 —— 正文里凭空出现一处加粗，非常刺眼。

    这里不依赖 WPS 的心情，直接把**全部** REF 结果统一处理，结果可复现。
    """
    body = pkg.body
    if body is None:
        return {"fields": 0, "cleaned": 0}
    fields = cleaned = 0
    for p in body.iter(q("p")):
        state = None
        code_els = []
        result_runs = []
        for r in p.findall(q("r")):
            fc = r.find(q("fldChar"))
            ftype = (fc.get(q("fldCharType")) or "").lower() if fc is not None else ""
            if ftype == "begin":
                if state == "result" and _is_ref_field(code_els):
                    fields += 1
                    cleaned += 1 if _clean_ref(code_els, result_runs) else 0
                state, code_els, result_runs = "code", [], []
                continue
            if ftype == "separate":
                if state == "code":
                    state = "result"
                continue
            if ftype == "end":
                if state == "result" and _is_ref_field(code_els):
                    fields += 1
                    cleaned += 1 if _clean_ref(code_els, result_runs) else 0
                state, code_els, result_runs = None, [], []
                continue
            if state == "code":
                it = r.find(q("instrText"))
                if it is not None and it.text:
                    code_els.append(it)
            elif state == "result":
                result_runs.append(r)
    if cleaned:
        pkg.mark_dirty("word/document.xml")
    return {"fields": fields, "cleaned": cleaned}


# ---------------------------------------------------------------- 目录刷新

def set_update_fields(pkg: DocxPackage, value: bool = True):
    """在 settings.xml 里置 updateFields —— 让 Word/WPS 打开时自动更新域。"""
    try:
        st = pkg.xml("word/settings.xml")
    except KeyError:
        st = etree.Element(q("settings"), nsmap={"w": root_ns()})
        pkg.parts["word/settings.xml"] = etree.tostring(
            st, xml_declaration=True, encoding="UTF-8", standalone=True)
        pkg.order.append("word/settings.xml")
        pkg._xml["word/settings.xml"] = st
        _register_settings_part(pkg)
    old = st.find(q("updateFields"))
    if old is not None:
        st.remove(old)
    el = etree.Element(q("updateFields"))
    el.set(q("val"), "1" if value else "0")
    st.insert(0, el)
    pkg.mark_dirty("word/settings.xml")


def _register_settings_part(pkg: DocxPackage):
    try:
        ct = pkg.xml("[Content_Types].xml")
    except KeyError:
        return
    if not any(o.get("PartName") == "/word/settings.xml"
               for o in ct.findall("{%s}Override" % CT_NS)):
        o = etree.SubElement(ct, "{%s}Override" % CT_NS)
        o.set("PartName", "/word/settings.xml")
        o.set("ContentType", "application/vnd.openxmlformats-officedocument."
                             "wordprocessingml.settings+xml")
    pkg.mark_dirty("[Content_Types].xml")
    try:
        rels = pkg.xml("word/_rels/document.xml.rels")
    except KeyError:
        return
    if not any(r.get("Type", "").endswith("/settings")
               for r in rels.findall("{%s}Relationship" % PR_NS)):
        ids = [r.get("Id") for r in rels.findall("{%s}Relationship" % PR_NS)]
        n = 1
        while ("rId%d" % n) in ids:
            n += 1
        r = etree.SubElement(rels, "{%s}Relationship" % PR_NS)
        r.set("Id", "rId%d" % n)
        r.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings")
        r.set("Target", "settings.xml")
    pkg.mark_dirty("word/_rels/document.xml.rels")


def _set_range_font(rng, cn_font, en_font, size_pt, line_rule, line_value,
                    bold=False, align=None, space_before=None, space_after=None):
    """给一个 Range 统一设字体/字号/行距/缩进（用于刚生成的目录）。"""
    f = rng.Font
    if cn_font:
        f.NameFarEast = cn_font
    if en_font:
        f.NameAscii = en_font
        f.NameOther = en_font
    if size_pt:
        f.Size = float(size_pt)
    f.Bold = -1 if bold else 0
    n = 0
    try:
        n = rng.Paragraphs.Count
    except Exception:
        n = 0
    for i in range(1, n + 1):
        pf = rng.Paragraphs(i).Format
        # **只取消首行缩进，不动"文本之前"（左缩进）** ——
        # 目录各级靠左缩进体现层级，左缩进必须保留（由目录样式定义给出）。
        pf.FirstLineIndent = 0
        # 对齐与段前后必须显式刷：WPS 生成目录条目时会带上自己的直接格式，
        # 只改样式定义盖不住（实测：57 条目录条目全部因"对齐/段前/段后"不合规）。
        if align:
            pf.Alignment = {"left": 0, "center": 1, "right": 2,
                            "both": 3, "distribute": 3}.get(align, 0)
        if space_before is not None:
            pf.SpaceBefore = float(space_before)
        if space_after is not None:
            pf.SpaceAfter = float(space_after)
        if line_rule == "auto" and line_value:
            v = float(line_value)
            pf.LineSpacingRule = {1.0: 0, 1.5: 1, 2.0: 2}.get(round(v, 2), 5)
            if pf.LineSpacingRule == 5:
                try:
                    pf.LineSpacing = v * 12.0
                except Exception:
                    pass
        elif line_rule in ("exact", "atLeast") and line_value:
            pf.LineSpacingRule = 4 if line_rule == "exact" else 3
            pf.LineSpacing = float(line_value)


def refresh_fields_via_com(path: str, toc_font: dict = None,
                           passes: int = 3) -> dict:
    """
    用 WPS/Word COM 打开文档、更新域（含目录），再存回。

    这是"更新目录"唯一可靠的做法：纯 XML 只能**请求**Word 更新（updateFields），
    真正重排目录必须由 Office 引擎执行。

    toc_font：给了就**把刚生成的目录按正文格式刷一遍**（字体/字号/行距/无缩进）。
    目录由 WPS 的"引用→目录"机制自动生成，生成后再套字体是稳妥做法 ——
    样式定义我们也已经改过，这里是双保险。
    """
    from . import convert as C
    name, app = C.get_engine()
    if app is None:
        return {"ok": False, "engine": None,
                "error": "未找到可用的 WPS / Word COM 接口，已改为在 settings.xml 里"
                         "置 updateFields，打开文档时会提示更新域"}
    doc = None
    try:
        doc = app.Documents.Open(path)
        # **必须连做多轮**：交叉引用按文档顺序求值，"写在题注之前"的引用
        # 第一轮只能拿到题注尚未算出的旧值，第二~三轮才收敛到正确编号（实测）。
        for _ in range(max(1, passes)):
            doc.Fields.Update()
        tocs = 0
        paragraphs = 0
        try:
            for i in range(1, doc.TablesOfContents.Count + 1):
                toc = doc.TablesOfContents(i)
                toc.Update()
                tocs += 1
                if toc_font:
                    _set_range_font(toc.Range,
                                    toc_font.get("cn_font"), toc_font.get("en_font"),
                                    toc_font.get("size_pt"),
                                    toc_font.get("line_rule"),
                                    toc_font.get("line_value"),
                                    bold=False,
                                    align=toc_font.get("align"),
                                    space_before=toc_font.get("space_before_pt"),
                                    space_after=toc_font.get("space_after_pt"))
                    paragraphs += toc.Range.Paragraphs.Count
        except Exception:
            pass
        # ⚠ 目录更新之后**不能再调用 Fields.Update()**：实测它会把目录域重新求值、
        # 用 WPS 默认样式重建条目，刚刷好的目录格式（字体/字号/行距/缩进）会全部丢失。
        # ==== 收尾检查：重新分页 + 报告总页数与目录页码 ====
        pages = 0
        toc_sample = []
        try:
            doc.Repaginate()
            pages = doc.ComputeStatistics(2)          # wdStatisticPages
            for i in range(1, doc.TablesOfContents.Count + 1):
                txt = doc.TablesOfContents(i).Range.Text or ""
                for line in txt.split("\r"):
                    line = line.strip()
                    if line:
                        toc_sample.append(line.replace("\t", " … "))
                    if len(toc_sample) >= 8:
                        break
                break
        except Exception:
            pass
        doc.Save()
        return {"ok": True, "engine": name, "toc_count": tocs,
                "passes": passes, "pages": pages, "toc_sample": toc_sample,
                "toc_paragraphs_formatted": paragraphs}
    except Exception as ex:
        return {"ok": False, "engine": name, "error": str(ex)}
    finally:
        if doc is not None:
            try:
                doc.Close(0)
            except Exception:
                pass
