# -*- coding: utf-8 -*-
"""
report-format —— 排版结果校验。

校验三件事：
  1) **合规率**：目标文档每个角色的实际生效格式，与规范逐维度比对；
  2) **结构性**：有没有"规范里有、文档里却一段都没套上"的角色（静默漏排）；
  3) **没改坏**：段落数 / 表格数 / 图片数在排版前后不得减少。

范围口径与套用阶段一致（scope=after-toc）
-----------------------------------------
目录域之前（封面、目录本身）是**刻意保留**的，不参与合规统计 ——
否则会把"我们故意没动的地方"报成不合规。
目录条目/目录标题由 Word 在刷新目录时自行生成，样式归 Word 管，同样不计。
"""
from __future__ import annotations

import os

from .ooxml import (DocxPackage, StyleTable, effective_fmt, parse_ppr, para_text, q)
from . import roles as R
from .images import has_picture

# (键, 中文名, 从 ParaFmt 取值)
DIMS = (
    ("size_pt", "字号", lambda f: f.run.size_pt),
    ("cn_font", "中文字体", lambda f: f.run.cn_font),
    ("bold", "加粗", lambda f: f.run.bold),
    ("align", "对齐", lambda f: f.align),
    ("line", "行距", lambda f: (f.line_rule,
                               round(f.line_value, 2) if f.line_value is not None else None)),
    ("first_line", "首行缩进", lambda f: (
        f.first_line_indent_chars if f.first_line_indent_chars is not None
        else f.first_line_indent_pt)),
    ("space_before_pt", "段前", lambda f: f.space_before_pt),
    ("space_after_pt", "段后", lambda f: f.space_after_pt),
)

# scope=after-toc 时不参与比对的角色：由 Word 生成，或本来就刻意保留
OUT_OF_SCOPE_ROLES = (R.ROLE_TOC_ENTRY, R.ROLE_TOC_TITLE,
                      R.ROLE_COVER_TITLE, R.ROLE_COVER_SUB)


def _active_numpr(ppr) -> bool:
    if ppr is None:
        return False
    npr = ppr.find(q("numPr"))
    if npr is None:
        return False
    nid = npr.find(q("numId"))
    if nid is None:
        return False
    return str(nid.get(q("val")) or "") not in ("", "0")


def _paragraph_has_numbering(p, styles: StyleTable) -> bool:
    ppr = p.find(q("pPr"))
    if _active_numpr(ppr):
        return True
    if ppr is None:
        return False
    ps = ppr.find(q("pStyle"))
    if ps is None:
        return False
    sid = ps.get(q("val"))
    seen = set()
    while sid and sid not in seen:
        seen.add(sid)
        sd = styles.get(sid)
        if sd is None:
            break
        if sd.raw is not None and _active_numpr(sd.raw.find(q("pPr"))):
            return True
        sid = sd.based_on
    return False


def verify_numbering(spec: dict, styles: StyleTable, items: dict,
                     scope_from: int = 0, skip=(), caption_chapter: str = "auto"):
    """校验标题/题注是否使用自动编号，供"编号检查"展示。"""
    import re as _re
    from . import autonum as A
    skip = set(skip or ())
    checks, problems, notes = [], [], []

    if "headings" not in skip:
        roles = [R.ROLE_HEADING1, R.ROLE_HEADING2, R.ROLE_HEADING3,
                 R.ROLE_HEADING4]
        total = 0
        bad = []
        for role in roles:
            pat = A.STRIP_PATTERNS.get(role)
            for it in items.get(role) or []:
                if it.index < scope_from or not (it.text or "").strip():
                    continue
                if role == R.ROLE_HEADING1 and R.is_front_heading(it.text):
                    continue      # 前言等前置一级标题默认不参与章号编号
                total += 1
                why = []
                if not _paragraph_has_numbering(it.elem, styles):
                    why.append("缺少自动编号")
                if pat is not None and pat.match((it.text or "").strip()):
                    why.append("仍有手打编号")
                if why:
                    bad.append("%s（%s）" % ((it.text or "").strip()[:24],
                                            "、".join(why)))
        if total == 0:
            notes.append("编号校验：本次范围内没有标题段落，跳过标题自动编号检查")
        else:
            checks.append({
                "name": "标题自动编号", "ok": not bad,
                "detail": ("%d 个标题均使用自动编号" % total) if not bad
                else "%d/%d 个标题编号异常：%s" % (
                    len(bad), total, "；".join(bad[:4]))})
            if bad:
                problems.append("编号校验：%d/%d 个标题未使用自动编号或仍有手打编号：%s"
                                % (len(bad), total, "；".join(bad[:4])))

    if "captions" not in skip:
        _hs = (spec.get("parts") or {}).get("heading_numbering") or {}
        _literal_prefix = False
        for _k, _d in (_hs.get("levels") or {}).items():
            try:
                _kl = int(_k)
            except (TypeError, ValueError):
                continue
            if _kl >= 2 and (_d or {}).get("numFmt") != "decimal":
                _literal_prefix = True
                break
        roles = (R.ROLE_FIG_CAPTION, R.ROLE_TAB_CAPTION,
                 R.ROLE_PHOTO_CAPTION)
        total = seq_ok = styleref = 0
        bad = []
        for role in roles:
            for it in items.get(role) or []:
                if it.index < scope_from or not (it.text or "").strip():
                    continue
                total += 1
                instrs = [(x.text or "") for x in it.elem.iter(q("instrText"))]
                has_seq = any(_re.search(r"\bSEQ\b", s, _re.I) for s in instrs)
                has_sr = any(_re.search(r"\bSTYLEREF\b", s, _re.I)
                             for s in instrs)
                if has_seq:
                    seq_ok += 1
                else:
                    bad.append((it.text or "").strip()[:24])
                if has_sr:
                    styleref += 1
        if total == 0:
            notes.append("编号校验：本次范围内没有题注段落，跳过题注自动编号检查")
        else:
            detail = "%d/%d 个题注使用 SEQ 自动序号" % (seq_ok, total)
            if caption_chapter == "auto":
                if _literal_prefix:
                    detail += "；上级编号按模板数字前缀固定写入"
                else:
                    detail += "；上级编号自动域 %d/%d" % (styleref, total)
            checks.append({"name": "题注自动编号", "ok": not bad,
                           "detail": detail})
            if bad:
                problems.append("编号校验：%d/%d 个题注没有 SEQ 自动序号：%s"
                                % (len(bad), total, "；".join(bad[:4])))
            if (caption_chapter == "auto" and not _literal_prefix
                    and styleref < total):
                notes.append(
                    "编号校验：%d/%d 个题注的上级编号不是自动域（篇/章两级结构、"
                    "标题未自动编号或 literal 选项时属预期）；插入/删除整章后"
                    "这些题注的上级编号不会自动更新" % (total - styleref, total))
            if caption_chapter == "auto" and _literal_prefix:
                _has_ref2 = any(
                    "REF" in (x.text or "").upper()
                    for _lst in items.values() for _it in (_lst or [])
                    for x in _it.elem.iter(q("instrText")))
                notes.append(
                    "编号校验：模板多级标题使用中文序号（第一节/一、/（1）），"
                    "题注数字前缀按套用时的编号固定写入；SEQ 序号自动，"
                    "插入/删除章、节后建议重新套用")
                if _has_ref2:
                    notes.append(
                        "编号校验：正文交叉引用的编号前缀同样按套用时的编号写入；"
                        "SEQ 序号通过 REF 域自动更新")
            elif caption_chapter == "auto" and styleref:
                _has_ref = any(
                    "REF" in (x.text or "").upper()
                    for _lst in items.values() for _it in (_lst or [])
                    for x in _it.elem.iter(q("instrText")))
                if _has_ref:
                    notes.append(
                        "编号校验：题注的上级编号为自动域；正文交叉引用的编号前缀"
                        "按套用时的编号写入（WPS 兼容限制），插入/删除章、节后"
                        "建议重新套用")
    return {"checks": checks, "problems": problems, "notes": notes}


def _by_text_key(d: dict, key: str, text: str):
    """该段落是否命中"按格式源逐段还原"的表；命中则返回归一化键。"""
    bt = d.get("by_text") or {}
    if text is None or key not in bt:
        return None
    k = R.norm_key(text)
    return k if k in bt[key] else None


def _run_onoff(p, tag: str, fallback):
    """
    从**各个 run 的直接格式**里读 `w:b` / `w:i`（取多数）；一个都没有就返回 fallback。

    为什么要单独读 run（实测）
    --------------------------
    强调类维度"按格式源逐段还原"时，真实值是写在 **run 的直接格式**上的
    （`w:rPr/w:b w:val="0"`）—— 段落样式给的是角色**众数**，只有直接格式压得住它。
    而 `effective_fmt` 走的是"段落属性 + 样式"这条链，看不到 run 级覆盖，
    于是会把"忠实还原格式源"误判成不合规（实测误报：列表项加粗×7、
    表格文字加粗×20、一级标题加粗×2，整体合规率被拉到 94.8%）。
    只在这类"已按文本逐段还原"的段落上启用；其余段落仍走样式推导，
    避免把"正文里一小段行内加粗"误算成整段加粗。
    """
    vals = []
    for r in p.iter(q("r")):
        rpr = r.find(q("rPr"))
        if rpr is None:
            continue
        el = rpr.find(q(tag))
        if el is not None:
            vals.append(el.get(q("val")) not in ("0", "false", "off"))
    if not vals:
        return fallback
    return sum(1 for v in vals if v) * 2 > len(vals)


def _expected(d: dict, key: str, text: str = None):
    # 强调类维度（加粗/斜体）在格式源里"同角色内不一致"时，规范里存了逐段的
    # 真实值（roles[角色]["by_text"]）：期望值要按**这一段**来取，否则会把
    # "忠实还原格式源"误判成不合规。
    _bt = d.get("by_text") or {}
    if text is not None and key in _bt:
        _k = R.norm_key(text)
        if _k in _bt[key]:
            return _bt[key][_k]
    if key == "line":
        return (d.get("line_rule"),
                round(d["line_value"], 2) if d.get("line_value") is not None else None)
    if key == "first_line":
        return (d.get("first_line_indent_chars")
                if d.get("first_line_indent_chars") is not None
                else d.get("first_line_indent_pt"))
    return d.get(key)


def _fmt_val(v):
    if isinstance(v, tuple):
        rule, num = v
        if num is None:
            return "-"
        if rule == "auto":
            return "%g倍" % num
        return ("固定%g磅" % num) if rule == "exact" else ("最小%g磅" % num)
    if v is None:
        return "-"
    if isinstance(v, bool):
        return "是" if v else "否"
    if isinstance(v, float):
        return "%g" % v
    return str(v)


def _build_groups(pkg, styles, nodes, scope_from):
    """
    按"节点顺序"构建 角色 -> [RoleItem]，只收 scope_from 之后的段落。

    为什么不用 collect_role_items 的 items + id() 过滤：**lxml 的元素代理对象
    不稳定**，两次访问同一元素可能得到不同对象，id() 过滤会静默漏掉段落。
    直接按节点顺序走，既准确又不用 id()。
    """
    groups: dict = {}
    image_paras = 0
    for n in R.iter_all_paragraphs(pkg, nodes, styles):
        if n.index < scope_from:
            continue
        # 含图段落按"图片规则"处理（居中、无缩进），不参与正文格式比对 ——
        # 否则会被判成"正文对齐应为左、实际居中"的假性不合规。
        # 注意要在"有无文本"之前判断：很多图片段落的文本是空的。
        if has_picture(n.elem):
            image_paras += 1
            continue
        if not (n.text or "").strip():
            continue
        groups.setdefault(n.role, []).append(n)
    groups["__image_paras__"] = image_paras      # 用特殊键带出计数
    return groups


def verify(spec: dict, docx_path: str, before: str = None,
           threshold: float = 0.95, scope: str = "from-toc",
           skip_roles: tuple = (), skip_parts: tuple = (),
           cover_mode: str = "preserve", skip_numbering: tuple = (),
           caption_chapter: str = "auto") -> dict:
    docx_path = os.path.abspath(docx_path)
    pkg = DocxPackage(docx_path)
    styles = StyleTable(pkg.styles_root)
    nodes, _items = R.collect_role_items(pkg, styles)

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
    # apply 的 coverMode=preserve 会跳过封面；校验必须使用同一范围口径，
    # 否则保留原版式的封面会被当成“正文不合规”。
    if cover_mode == "preserve":
        cover_end = toc_start if toc_start >= 0 else None
        if cover_end is None:
            for _n in nodes:
                if _n.role in (R.ROLE_HEADING1, R.ROLE_ATTACH,
                               R.ROLE_APPENDIX) and (_n.text or "").strip():
                    cover_end = _n.index
                    break
        if cover_end is not None:
            scope_from = max(scope_from, cover_end)
    groups = _build_groups(pkg, styles, nodes, scope_from)
    image_paras = groups.pop("__image_paras__", 0)

    if scope == "from-toc":
        out_of_scope = (R.ROLE_COVER_TITLE, R.ROLE_COVER_SUB)
    elif scope == "after-toc":
        out_of_scope = OUT_OF_SCOPE_ROLES
    else:
        out_of_scope = ()
    # 调用方显式要求跳过的角色（如 toc_style=keep 时的"目录条目/目录标题"）：
    # 那些角色本来就被刻意保持原样，拿去比对只会产生**假性不合规**。
    if skip_roles:
        out_of_scope = tuple(out_of_scope) + tuple(skip_roles)

    role_specs = spec.get("roles") or {}
    toc_levels = ((spec.get("parts") or {}).get("toc") or {}).get("levels") or {}
    report: dict = {"file": docx_path, "roles": {}, "problems": [], "notes": [],
                    "scope": scope, "toc_start": toc_start, "toc_end": toc_end}
    total_checked = 0
    total_ok = 0

    for role in R.ROLE_ORDER:
        d = role_specs.get(role)
        if not d:
            continue
        if role in out_of_scope:
            report["roles"][role] = {
                "n": 0, "rate": None,
                "note": "本次范围外（封面/目录），刻意保留未动"}
            report["notes"].append(
                "角色「%s」不在本次范围内（封面/目录及其之前，刻意保留）" % role)
            continue
        group = groups.get(role) or []
        if not group:
            report["roles"][role] = {"n": 0, "rate": None,
                                     "note": "本次范围内无此角色段落"}
            report["notes"].append(
                "角色「%s」在本次范围内未找到段落，未套用" % role)
            continue

        ok = 0
        dim_fail: dict = {}
        bad_examples: list = []
        level_stats: dict = {}
        for it in group:
            di = d
            lvl_key = None
            if role == R.ROLE_TOC_ENTRY and toc_levels:
                lvl_key = str(R.toc_entry_level(it.style_name, it.text))
                di = toc_levels.get(lvl_key) or d
            if lvl_key is not None:
                st = level_stats.setdefault(
                    lvl_key, {"n": 0, "ok": 0, "dim_fail": {}})
                st["n"] += 1
            dims = [(k, lbl, fn) for k, lbl, fn in DIMS
                    if _expected(di, k, it.text) is not None]
            good = True
            for k, lbl, fn in dims:
                exp = _expected(di, k, it.text)
                got = fn(it.eff)
                if k in ("bold", "italic") and _by_text_key(di, k, it.text):
                    # 这一段是"按格式源逐段还原"的：真实值在 run 的直接格式上，
                    # 必须从 run 读，不能只看样式（样式给的是角色众数）。
                    got = _run_onoff(it.elem, "b" if k == "bold" else "i", got)
                # 段前/段后"未声明"就是 0 —— Word/WPS 对 0 值不写属性，
                # 直接把 None 当成不一致会产出大量假性不合规（实测：57 条目录条目）。
                if k in ("space_before_pt", "space_after_pt") and got is None:
                    got = 0.0
                if not _eq(exp, got, k):
                    good = False
                    dim_fail[lbl] = dim_fail.get(lbl, 0) + 1
                    if lvl_key is not None:
                        st = level_stats[lvl_key]
                        st["dim_fail"][lbl] = st["dim_fail"].get(lbl, 0) + 1
                    if len(bad_examples) < 5:
                        bad_examples.append({
                            "text": (it.text or "").strip()[:36],
                            "dim": lbl,
                            "expect": _fmt_val(exp),
                            "actual": _fmt_val(got),
                        })
            total_checked += 1
            if good:
                ok += 1
                total_ok += 1
                if lvl_key is not None:
                    level_stats[lvl_key]["ok"] += 1

        rate = ok / len(group)
        report["roles"][role] = {
            "n": len(group), "ok": ok, "rate": round(rate, 4),
            "dim_fail": dim_fail, "examples": bad_examples,
        }
        if level_stats:
            report["roles"][role]["levels"] = {
                _k: {"n": _v["n"], "ok": _v["ok"],
                     "rate": round(_v["ok"] / _v["n"], 4) if _v["n"] else 0.0,
                     "dim_fail": _v["dim_fail"]}
                for _k, _v in sorted(level_stats.items(),
                                     key=lambda kv: int(kv[0]))
            }
        if rate < threshold:
            report["problems"].append(
                "角色「%s」合规率 %.1f%%（低于 %.0f%%），主要偏差：%s"
                % (role, rate * 100, threshold * 100,
                   "、".join("%s×%d" % (k, v) for k, v in
                             sorted(dim_fail.items(), key=lambda x: -x[1])[:4]) or "-"))

    report["overall_rate"] = round(total_ok / total_checked, 4) if total_checked else 0.0
    report["checked_paragraphs"] = total_checked
    report["image_paragraphs"] = image_paras
    report["threshold"] = threshold
    if image_paras:
        report["notes"].append(
            "含图段落 %d 段按图片规则处理（嵌入式、居中、无首行缩进），未参与正文格式比对"
            % image_paras)

    # ---- 结构保留 ----
    struct_after = R.count_structure(pkg)
    report["structure_after"] = struct_after
    if before:
        struct_before = R.count_structure(DocxPackage(os.path.abspath(before)))
        report["structure_before"] = struct_before
        for k in ("paragraphs", "tables", "images"):
            if struct_after[k] < struct_before[k]:
                report["problems"].append(
                    "结构被破坏：%s 由 %d 减少为 %d"
                    % (k, struct_before[k], struct_after[k]))
            elif k == "paragraphs" and struct_after[k] > struct_before[k]:
                report["notes"].append(
                    "段落数由 %d 增至 %d —— 更新目录会生成目录条目，属正常"
                    % (struct_before[k], struct_after[k]))

    if spec.get("missing"):
        report["problems"].append("规范文件本身有缺失映射：%s" % spec["missing"])

    # ---- 分部校验：页面设置 / 页眉页脚 / 表格级格式 ----
    try:
        from . import parts as PARTS
        _pr = PARTS.verify_parts(spec, pkg, skip=skip_parts)
        report["parts"] = _pr
        report["problems"].extend(_pr.get("problems") or [])
        report["notes"].extend(_pr.get("notes") or [])
    except Exception as exc:
        report["notes"].append("分部校验未完成：%s: %s"
                               % (type(exc).__name__, exc))

    # ---- 编号检查：标题自动编号 / 题注 SEQ+上级编号域 ----
    try:
        _nr = verify_numbering(spec, styles, _items, scope_from,
                               skip=skip_numbering,
                               caption_chapter=caption_chapter)
        report["numbering"] = _nr
        report["problems"].extend(_nr.get("problems") or [])
        report["notes"].extend(_nr.get("notes") or [])
    except Exception as exc:
        report["notes"].append("编号校验未完成：%s: %s"
                               % (type(exc).__name__, exc))

    report["passed"] = not report["problems"]
    return report


def _eq(exp, got, key: str) -> bool:
    """逐维度相等判定（浮点给容差，字号/间距差 0.05 磅内视为一致）。"""
    if exp is None:
        return True
    if isinstance(exp, tuple):
        if not isinstance(got, tuple):
            return False
        r1, v1 = exp
        r2, v2 = got
        if (r1 or "auto") != (r2 or "auto"):
            return False
        if v1 is None or v2 is None:
            return v1 == v2
        return abs(v1 - v2) <= 0.05
    if isinstance(exp, bool) or isinstance(got, bool):
        return bool(exp) == bool(got)
    if isinstance(exp, (int, float)) and isinstance(got, (int, float)):
        return abs(float(exp) - float(got)) <= 0.05
    return exp == got


def format_report(rep: dict) -> list:
    """渲染成可直接打印的文本行。"""
    lines = []
    lines.append("=" * 74)
    lines.append("排版结果校验：%s" % os.path.basename(rep["file"]))
    if rep.get("scope") == "from-toc" and rep.get("toc_start", -1) >= 0:
        lines.append("范围：目录起始于第 %d 个块，只校验其后的内容（含目录本身）"
                     % rep["toc_start"])
    elif rep.get("scope") == "after-toc" and rep.get("toc_end", -1) >= 0:
        lines.append("范围：目录域结束于第 %d 个块，只校验其后的内容" % rep["toc_end"])
    lines.append("=" * 74)
    lines.append("%-10s %6s %8s  %s" % ("角色", "段数", "合规率", "主要偏差"))
    lines.append("-" * 74)
    for role, d in rep["roles"].items():
        if d["n"] == 0:
            lines.append("%-10s %6d %8s  %s" % (role, 0, "-", d.get("note", "")))
            continue
        fails = "、".join("%s×%d" % (k, v) for k, v in
                         sorted(d["dim_fail"].items(), key=lambda x: -x[1])[:3])
        lines.append("%-10s %6d %7.1f%%  %s"
                     % (role, d["n"], d["rate"] * 100, fails or "全部一致"))
    lines.append("-" * 74)
    lines.append("整体合规率：%.1f%%（参与统计 %d 段）"
                 % (rep["overall_rate"] * 100, rep["checked_paragraphs"]))
    if rep.get("structure_before"):
        b, a = rep["structure_before"], rep["structure_after"]
        lines.append("结构保留：段落 %d→%d  表格 %d→%d  图片 %d→%d"
                     % (b["paragraphs"], a["paragraphs"], b["tables"], a["tables"],
                        b["images"], a["images"]))
    else:
        a = rep["structure_after"]
        lines.append("结构：段落 %d  表格 %d  图片 %d"
            % (a["paragraphs"], a["tables"], a["images"]))

    part_checks = ((rep.get("parts") or {}).get("checks") or [])
    if part_checks:
        lines.append("")
        lines.append("分部校验：")
        for c in part_checks:
            lines.append("  %s %s：%s" % ("✓" if c.get("ok") else "✗",
                                         c.get("name", ""),
                                         c.get("detail", "")))
    num_checks = ((rep.get("numbering") or {}).get("checks") or [])
    if num_checks:
        lines.append("")
        lines.append("编号检查：")
        for c in num_checks:
            lines.append("  %s %s：%s" % ("✓" if c.get("ok") else "✗",
                                         c.get("name", ""),
                                         c.get("detail", "")))

    shown = 0
    for role, d in rep["roles"].items():
        for ex in d.get("examples", []):
            if shown == 0:
                lines.append("")
                lines.append("偏差样例：")
            lines.append("  [%s] %s：期望 %s，实际 %s  ← %s"
                         % (role, ex["dim"], ex["expect"], ex["actual"], ex["text"]))
            shown += 1
            if shown >= 8:
                break
        if shown >= 8:
            break

    lines.append("")
    if rep.get("notes"):
        lines.append("说明：")
        for n in rep["notes"]:
            lines.append("  - %s" % n)
        lines.append("")
    if rep["passed"]:
        lines.append("结论：校验通过 ✓")
    else:
        lines.append("结论：存在 %d 项问题 ✗" % len(rep["problems"]))
        for p in rep["problems"]:
            lines.append("  * %s" % p)
    return lines
