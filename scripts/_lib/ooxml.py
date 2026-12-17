# -*- coding: utf-8 -*-
"""
report-format —— OOXML 底层工具层。

只依赖 lxml + 标准库，负责：
  * docx 包的解压/回写（只重写改动过的部件，图片/字体/主题原样保留）
  * w: 命名空间便捷访问
  * 段落/样式的"格式指纹"抽取（字体、字号、行距、缩进、对齐、编号）
  * 完整继承链解析：docDefaults -> ...basedOn... -> 样式自身 -> 段落直接格式
"""
from __future__ import annotations

import os
import re
import shutil
import zipfile
from dataclasses import dataclass, field
from typing import Optional

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS = {"w": W, "r": R}

# OOXML 里字号用"半磅"表示；中文字号名 -> 磅值
CN_FONT_SIZE = {
    "初号": 42.0, "小初": 36.0,
    "一号": 26.0, "小一": 24.0,
    "二号": 22.0, "小二": 18.0,
    "三号": 16.0, "小三": 15.0,
    "四号": 14.0, "小四": 12.0,
    "五号": 10.5, "小五": 9.0,
    "六号": 7.5, "小六": 6.5,
    "七号": 5.5, "八号": 5.0,
}
# 磅值 -> 中文字号名
PT_TO_CN = {}
for _n, _v in CN_FONT_SIZE.items():
    PT_TO_CN.setdefault(_v, _n)


def q(tag: str) -> str:
    """把 'pPr' 变成 '{ns}pPr'。"""
    return "{%s}%s" % (W, tag)


def mq(tag: str) -> str:
    """把 'oMath' 变成 '{math-ns}oMath'。"""
    return "{%s}%s" % (M, tag)


def halfpt_to_pt(v) -> Optional[float]:
    try:
        return int(v) / 2.0
    except (TypeError, ValueError):
        return None


def pt_to_cn_name(pt: float) -> str:
    """磅值 -> 最接近的中文字号名（用于生成人类可读的规范说明）。"""
    if pt is None:
        return ""
    best, bestd = "", 1e9
    for name, val in CN_FONT_SIZE.items():
        d = abs(val - pt)
        if d < bestd:
            best, bestd = name, d
    return best if bestd < 0.6 else ""


# ---------------------------------------------------------------- 格式指纹

@dataclass
class RunFmt:
    """字符级格式。None 表示"继承"，不是"无"。"""
    cn_font: Optional[str] = None      # w:rFonts/@w:eastAsia
    en_font: Optional[str] = None      # w:rFonts/@w:ascii
    size_pt: Optional[float] = None
    bold: Optional[bool] = None
    italic: Optional[bool] = None
    color: Optional[str] = None
    underline: Optional[bool] = None

    def label(self) -> str:
        parts = []
        if self.cn_font:
            parts.append(self.cn_font)
        if self.size_pt:
            cn = pt_to_cn_name(self.size_pt)
            parts.append("%g磅" % self.size_pt + ("(%s)" % cn if cn else ""))
        if self.bold:
            parts.append("加粗")
        return "".join(parts) or "-"


@dataclass
class ParaFmt:
    """段落级格式。"""
    style_id: str = ""
    style_name: str = ""
    align: Optional[str] = None            # left/center/right/both/distribute
    line_rule: Optional[str] = None        # auto(倍数) / exact(固定值) / atLeast
    line_value: Optional[float] = None     # auto -> 倍数; exact/atLeast -> 磅
    space_before_pt: Optional[float] = None
    space_after_pt: Optional[float] = None
    space_before_lines: Optional[float] = None
    space_after_lines: Optional[float] = None
    first_line_indent_chars: Optional[float] = None
    first_line_indent_pt: Optional[float] = None
    hanging_indent_chars: Optional[float] = None
    left_indent_chars: Optional[float] = None
    outline_level: Optional[int] = None
    num_id: Optional[str] = None
    ilvl: Optional[int] = None
    keep_with_next: Optional[bool] = None
    page_break_before: Optional[bool] = None
    run: RunFmt = field(default_factory=RunFmt)

    def fingerprint(self) -> tuple:
        """用于"视觉一致"比对的紧凑指纹（只含影响观感的维度）。"""
        return (
            self.align, self.line_rule, self.line_value,
            self.space_before_pt, self.space_after_pt,
            self.first_line_indent_chars, self.first_line_indent_pt,
            self.left_indent_chars, self.hanging_indent_chars,
            self.run.cn_font, self.run.size_pt, self.run.bold,
        )

    def describe(self) -> str:
        """生成中文规范描述，例如"黑体，小四，段前17磅，2倍行距"。"""
        p = []
        if self.run.cn_font:
            p.append(self.run.cn_font)
        if self.run.size_pt:
            cn = pt_to_cn_name(self.run.size_pt)
            p.append(cn if cn else "%g磅" % self.run.size_pt)
        if self.run.bold:
            p.append("加粗")
        if self.align:
            p.append({"center": "居中", "right": "右对齐", "both": "两端对齐",
                      "left": "左对齐", "distribute": "分散对齐"}.get(self.align, self.align))
        if self.line_rule == "auto" and self.line_value:
            p.append("%g倍行距" % self.line_value)
        elif self.line_rule in ("exact", "atLeast") and self.line_value:
            p.append("固定值%g磅" % self.line_value if self.line_rule == "exact"
                     else "最小值%g磅" % self.line_value)
        if self.space_before_pt is not None:
            p.append("段前%g磅" % self.space_before_pt)
        if self.space_after_pt is not None:
            p.append("段后%g磅" % self.space_after_pt)
        # 首行缩进：firstLineChars（字符）与 firstLine（磅）可能同时存在。
        # 两者同时出现时以 firstLineChars 为准（磅值被忽略），
        # 所以字符值存在时不再累述磅值 —— 否则会打印出
        # 「首行缩进2字符，首行缩进10磅」这种自相矛盾的描述。
        if self.first_line_indent_chars is not None:
            p.append("首行缩进%g字符" % self.first_line_indent_chars)
        elif self.first_line_indent_pt is not None:
            p.append("首行缩进%g磅" % self.first_line_indent_pt)
        if self.hanging_indent_chars is not None:
            p.append("悬挂缩进%g字符" % self.hanging_indent_chars)
        if self.left_indent_chars is not None:
            p.append("左缩进%g字符" % self.left_indent_chars)
        return "，".join(p) if p else "-"


# ---------------------------------------------------------------- 解析工具

def _val(el) -> Optional[str]:
    return None if el is None else el.get(q("val"))


def _onoff(el) -> Optional[bool]:
    """w:b / w:keepNext 之类：存在即 True；w:val="0"/"false" 为 False。"""
    if el is None:
        return None
    v = el.get(q("val"))
    if v is None:
        return True
    return v not in ("0", "false", "off")


def parse_rpr(rpr) -> RunFmt:
    """把 <w:rPr> 解析成 RunFmt。"""
    f = RunFmt()
    if rpr is None:
        return f
    rf = rpr.find(q("rFonts"))
    if rf is not None:
        # 注意：w:hint 只是"字体提示"，不是字体名，绝不能当作字体用
        f.cn_font = rf.get(q("eastAsia"))
        f.en_font = rf.get(q("ascii"))
    f.size_pt = halfpt_to_pt(_val(rpr.find(q("sz"))))
    f.bold = _onoff(rpr.find(q("b")))
    f.italic = _onoff(rpr.find(q("i")))
    u = rpr.find(q("u"))
    if u is not None:
        v = u.get(q("val"))
        f.underline = (v is None
                       or str(v).lower() not in ("none", "0", "false", "off"))
    c = rpr.find(q("color"))
    if c is not None:
        v = c.get(q("val"))
        if v and v != "auto":
            f.color = v
    return f


def parse_ppr(ppr) -> ParaFmt:
    """把 <w:pPr> 解析成 ParaFmt（不含样式继承，纯直接格式）。"""
    f = ParaFmt()
    if ppr is None:
        return f
    ps = ppr.find(q("pStyle"))
    if ps is not None:
        f.style_id = ps.get(q("val")) or ""
    j = ppr.find(q("jc"))
    if j is not None:
        f.align = j.get(q("val"))
    sp = ppr.find(q("spacing"))
    if sp is not None:
        lr = sp.get(q("lineRule"))
        lv = sp.get(q("line"))
        f.line_rule = lr or ("auto" if lv else None)
        if lv:
            try:
                f.line_value = int(lv) / 240.0 if f.line_rule == "auto" else int(lv) / 20.0
            except ValueError:
                pass
        f.space_before_pt = _tw_to_pt(sp.get(q("before")))
        f.space_after_pt = _tw_to_pt(sp.get(q("after")))
        f.space_before_lines = _num(sp.get(q("beforeLines")), 100.0)
        f.space_after_lines = _num(sp.get(q("afterLines")), 100.0)
    ind = ppr.find(q("ind"))
    if ind is not None:
        f.first_line_indent_chars = _num(ind.get(q("firstLineChars")), 100.0)
        f.first_line_indent_pt = _tw_to_pt(ind.get(q("firstLine")))
        f.hanging_indent_chars = _num(ind.get(q("hangingChars")), 100.0)
        f.left_indent_chars = _num(ind.get(q("leftChars")), 100.0)
    f.outline_level = _int(_val(ppr.find(q("outlineLvl"))))
    npr = ppr.find(q("numPr"))
    if npr is not None:
        f.num_id = _val(npr.find(q("numId")))
        f.ilvl = _int(_val(npr.find(q("ilvl"))))
    f.keep_with_next = _onoff(ppr.find(q("keepNext")))
    f.page_break_before = _onoff(ppr.find(q("pageBreakBefore")))
    f.run = parse_rpr(ppr.find(q("rPr")))
    return f


def _num(v, div):
    try:
        return float(v) / div
    except (TypeError, ValueError):
        return None


def _tw_to_pt(v) -> Optional[float]:
    """缇(twip) -> 磅。"""
    try:
        return round(int(v) / 20.0, 2)
    except (TypeError, ValueError):
        return None


def _int(v):
    try:
        return int(v)
    except (TypeError, ValueError):
        return None


# ---------------------------------------------------------------- docx 容器

class DocxPackage:
    """
    一个 .docx 的最小可用视图。

    设计要点：整包读进内存的字节字典，只有被显式改写的部件才会重新序列化，
    其余部件原样回写 —— 这样大素材里的图片、字体表、主题都不会丢。
    """

    def __init__(self, path: str):
        self.path = os.path.abspath(path)
        if not os.path.isfile(self.path):
            raise FileNotFoundError(self.path)
        self.parts: dict = {}
        self.order: list = []
        with zipfile.ZipFile(self.path) as z:
            for info in z.infolist():
                self.order.append(info.filename)
                self.parts[info.filename] = z.read(info.filename)
        self._dirty: set = set()
        self._xml: dict = {}

    # -- XML 部件访问 ---------------------------------------------------
    def xml(self, part: str) -> etree._Element:
        if part not in self._xml:
            if part not in self.parts:
                raise KeyError("part not found: %s" % part)
            self._xml[part] = etree.fromstring(self.parts[part])
        return self._xml[part]

    def mark_dirty(self, part: str) -> None:
        self._dirty.add(part)

    @property
    def document(self) -> etree._Element:
        return self.xml("word/document.xml")

    @property
    def body(self):
        return self.document.find(q("body"))

    @property
    def styles_root(self):
        try:
            return self.xml("word/styles.xml")
        except KeyError:
            return None

    def flush(self) -> None:
        """
        把内存里改动过的 XML 部件序列化回 `parts`。

        为什么需要它：`save()` 之前，`parts` 里存的还是**磁盘上的旧字节**，
        任何"按字节扫描文档找引用"的分析（例如清理无用样式）都会看到过期的内容 ——
        实测踩坑：清理样式时因为扫的是旧字节，把刚生成、段落正在引用的
        `RF_*` 样式当成"无用样式"删掉了，结果标题样式消失、目录重排出错。
        """
        for part in list(self._dirty):
            if part in self._xml:
                self.parts[part] = etree.tostring(
                    self._xml[part], xml_declaration=True,
                    encoding="UTF-8", standalone=True)

    def save(self, out_path: str) -> str:
        out_path = os.path.abspath(out_path)
        out_dir = os.path.dirname(out_path)
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        self.flush()
        tmp = out_path + ".tmp"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for name in self.order:
                if name in self.parts:
                    z.writestr(name, self.parts[name])
            # 新增部件
            for name, data in self.parts.items():
                if name not in self.order:
                    z.writestr(name, data)
        shutil.move(tmp, out_path)
        return out_path


# ---------------------------------------------------------------- 样式表

@dataclass
class StyleDef:
    style_id: str
    name: str
    stype: str = "paragraph"
    based_on: Optional[str] = None
    fmt: ParaFmt = field(default_factory=ParaFmt)
    raw: Optional[etree._Element] = None

    def describe(self) -> str:
        return self.fmt.describe()


class StyleTable:
    """styles.xml 的查询层，处理 docDefaults -> basedOn 的完整继承链。"""

    def __init__(self, root):
        self.by_id: dict = {}
        self.by_name: dict = {}
        self._resolved: dict = {}
        self.default_para_id: Optional[str] = None
        # docDefaults 是整篇文档的格式兜底，必须参与继承链，
        # 否则"宋体/小四"这类写在 docDefaults 里的字体信息会丢失。
        self.defaults = ParaFmt()
        if root is None:
            return
        dd = root.find(q("docDefaults"))
        if dd is not None:
            pdd = dd.find(q("pPrDefault"))
            if pdd is not None:
                self.defaults = parse_ppr(pdd.find(q("pPr")))
            rdd = dd.find(q("rPrDefault"))
            if rdd is not None:
                rdef = parse_rpr(rdd.find(q("rPr")))
                for name in RunFmt.__dataclass_fields__:
                    if getattr(self.defaults.run, name) is None:
                        setattr(self.defaults.run, name, getattr(rdef, name))
        for s in root.iter(q("style")):
            sid = s.get(q("styleId")) or ""
            nm_el = s.find(q("name"))
            name = nm_el.get(q("val")) if nm_el is not None else sid
            stype = s.get(q("type")) or "paragraph"
            based = _val(s.find(q("basedOn")))
            f = parse_ppr(s.find(q("pPr")))
            # 关键：OOXML 里 <w:style> 的字体/字号声明放在 **<w:rPr>**，
            # 而它是 <w:style> 的直接子元素，与 <w:pPr> 平级 ——
            # 不是 <w:pPr> 的子元素。只读 pPr 内部的 rPr 会静默丢弃
            # 所有样式级的字体/字号声明，直接影响规范提取的可信度。
            style_rpr = s.find(q("rPr"))
            if style_rpr is not None:
                rf = parse_rpr(style_rpr)
                for _n in RunFmt.__dataclass_fields__:
                    if getattr(f.run, _n) is None:
                        setattr(f.run, _n, getattr(rf, _n))
            if f.style_id == "":
                f.style_id = sid
            sd = StyleDef(sid, name, stype, based, f, s)
            self.by_id[sid] = sd
            self.by_name[(name or "").lower()] = sd
            if stype in (None, "paragraph") and s.get(q("default")) in ("1", "true"):
                self.default_para_id = sid

    def get(self, style_id: str) -> Optional[StyleDef]:
        return self.by_id.get(style_id)

    def get_by_name(self, name: str) -> Optional[StyleDef]:
        return self.by_name.get((name or "").lower())

    def resolved(self, style_id: str, _seen=None) -> ParaFmt:
        """docDefaults -> ...basedOn... -> 样式自身，子样式优先。"""
        if style_id in self._resolved:
            return _copy_fmt(self._resolved[style_id])
        _seen = _seen or set()
        sd = self.by_id.get(style_id)
        if sd is None or style_id in _seen:
            return _copy_fmt(self.defaults)
        _seen.add(style_id)
        base = self.resolved(sd.based_on, _seen) if sd.based_on else _copy_fmt(self.defaults)
        out = _merge_fmt(base, sd.fmt)
        out.style_id = style_id
        out.style_name = sd.name
        self._resolved[style_id] = out
        return _copy_fmt(out)

    def resolved_own(self, style_id: str, _seen=None) -> ParaFmt:
        """只解析样式自身及其 basedOn 链，不叠加 docDefaults。

        字符样式（w:rStyle）只在段落样式基础上覆盖它自己声明的属性；
        如果把 docDefaults 也叠进去，会把段落样式的字号/字体又压回默认值。
        """
        if not style_id:
            return ParaFmt()
        sd = self.by_id.get(style_id)
        if sd is None:
            return ParaFmt()
        _seen = _seen or set()
        if style_id in _seen:
            return ParaFmt()
        _seen.add(style_id)
        base = self.resolved_own(sd.based_on, _seen) if sd.based_on else ParaFmt()
        return _merge_fmt(base, sd.fmt)


def _copy_fmt(f: ParaFmt) -> ParaFmt:
    out = ParaFmt()
    for name in ParaFmt.__dataclass_fields__:
        if name == "run":
            continue
        setattr(out, name, getattr(f, name))
    out.run = RunFmt()
    for name in RunFmt.__dataclass_fields__:
        setattr(out.run, name, getattr(f.run, name))
    return out


def _merge_run(base: RunFmt, over: RunFmt) -> RunFmt:
    """只在 over 中显式声明的字段覆盖 base 的 RunFmt。"""
    out = RunFmt()
    for name in RunFmt.__dataclass_fields__:
        ov = getattr(over, name)
        setattr(out, name, ov if ov is not None else getattr(base, name))
    return out


def _merge_fmt(base: ParaFmt, over: ParaFmt) -> ParaFmt:
    """over 覆盖 base 中的非 None 字段。"""
    out = ParaFmt()
    for name in ParaFmt.__dataclass_fields__:
        if name == "run":
            continue
        bv = getattr(base, name)
        ov = getattr(over, name)
        setattr(out, name, ov if ov is not None else bv)
    out.run = RunFmt()
    for name in RunFmt.__dataclass_fields__:
        bv = getattr(base.run, name)
        ov = getattr(over.run, name)
        setattr(out.run, name, ov if ov is not None else bv)

    # ------------------------------------------------------------ 缩进优先级
    # OOXML 的 w:ind 可以同时带 firstLineChars（字符）与 firstLine（磅），
    # 二者不是叠加关系。按 [MS-OI29500] 2.1.44（Part 1 §17.3.1.12 ind）：
    #   "Word overrides non-character unit indents with related non-zero
    #    character unit indents applied earlier in the Style Hierarchy order."
    # 即：非零的"字符单位"缩进会覆盖磅值缩进。
    #
    # 这条很关键：集团模板的 GIS正文 写成 firstLine=200 firstLineChars=200，
    # 按"叠加"理解会得出 2 字符 + 10 磅 ≈ 2.8 字符 —— 而 Word/WPS 实际只按
    # 2 字符缩进。按错的理解去校验或排版，就会去"修"一个本来正确的东西。
    if out.first_line_indent_chars:
        out.first_line_indent_pt = None
    return out


def effective_run_of(r, base_run: RunFmt, styles: StyleTable) -> RunFmt:
    """单个 w:r 的实际生效字符格式（段落样式基座 → 字符样式 → run 直接格式）。"""
    rpr = r.find(q("rPr"))
    rf = base_run
    if rpr is not None:
        rs = rpr.find(q("rStyle"))
        if rs is not None and rs.get(q("val")):
            cs = styles.resolved_own(rs.get(q("val")))
            rf = _merge_run(rf, cs.run)
        rf = _merge_run(rf, parse_rpr(rpr))
    return rf


def effective_run_fmt(p, base: ParaFmt, styles: StyleTable) -> RunFmt:
    """
    取段落里“实际生效”的字符格式。

    为什么不能只看段落样式和 pPr/rPr（实测）：
      Word 里“选中文字改字体/字号/加粗”会把格式写在 w:r/w:rPr 上；
      pPr 里的 rPr 只是段落标记（¶）的格式，不是文字 run 的格式。
      旧实现完全忽略 w:r/w:rPr，结果提取一份直接格式的范本时中文字体全部变成
      null、12 磅加粗题注被读成 14 磅不加粗，套用后的文档字体/字号全错。

    多个 run 格式不一致时，按**文字字符数**加权取众数；并列时取先出现的格式。
    字符样式（w:rStyle）按“段落样式 → 字符样式链 → run 直接格式”的优先级叠加。
    """
    weights: dict = {}
    first: dict = {}
    base_run = _copy_fmt(base).run
    for r in p.iter(q("r")):
        char_count = sum(len(t.text or "") for t in r.iter()
                         if t.tag in (q("t"), mq("t")))
        if char_count <= 0:
            continue
        rf = effective_run_of(r, base_run, styles)
        sig = (rf.cn_font, rf.en_font, rf.size_pt, rf.bold, rf.italic,
               rf.color, rf.underline)
        if sig not in weights:
            weights[sig] = 0
            first[sig] = rf
        weights[sig] += char_count
    if not weights:
        return base_run
    best = max(weights, key=lambda s: weights[s])
    return first[best]


def effective_fmt(pfmt: ParaFmt, styles: StyleTable, p=None) -> ParaFmt:
    """段落样式定义 + 直接格式 + （可选）文字 run 级直接格式 = 实际生效格式。"""
    base_style = pfmt.style_id or styles.default_para_id
    base = styles.resolved(base_style) if base_style else ParaFmt()
    out = _merge_fmt(base, pfmt)
    sd = styles.get(pfmt.style_id)
    out.style_name = sd.name if sd else pfmt.style_name
    out.style_id = pfmt.style_id
    if p is not None:
        out.run = effective_run_fmt(p, out, styles)
    return out


# ---------------------------------------------------------------- 段落文本

def para_text(p) -> str:
    """取段落可见文本（含域结果的 w:t 与公式里的 m:t）。"""
    return "".join((t.text or "") for t in p.iter()
                   if t.tag in (q("t"), mq("t")))


def has_math(p) -> bool:
    """段落里是否有 OMML 公式对象（行内或独立显示都算）。"""
    return (p.find(".//" + mq("oMath")) is not None
            or p.find(".//" + mq("oMathPara")) is not None)


def display_math_paragraph(p) -> bool:
    """
    是否是“独立公式段”：有 OMML 公式，且普通文字只剩空白或题注式编号（如 （3.2））。

    行内公式夹在正文句子里的段落不能算公式段，否则整段正文会被套上公式样式。
    """
    if not has_math(p):
        return False
    wtext = "".join(t.text or "" for t in p.iter(q("t"))).strip()
    if not wtext:
        return True
    rest = re.sub(r"^[（(]?\s*\d+(?:[.\-－]\d+)*\s*[)）]?$", "", wtext)
    return not rest.strip()


def para_runs(p) -> list:
    return p.findall(q("r"))


def is_empty_para(p) -> bool:
    return para_text(p).strip() == ""
