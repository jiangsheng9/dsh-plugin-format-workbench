# -*- coding: utf-8 -*-
"""
第二步：把识别出的格式规范应用到需要排版的技术文档。

用法
----
    # ① 基本：按规范排版（默认只调整"目录之后"的内容）
    python scripts/apply_format.py 待排版文档.docx --spec spec.json -o 排版结果.docx

    # ② 一步到位：直接从格式源文档走
    python scripts/apply_format.py 待排版文档.docx --source 已排版报告.docx -o 排版结果.docx

    # ③ 全量：连同封面/目录一起重排
    python scripts/apply_format.py 待排版文档.docx --spec spec.json --scope all -o 结果.docx

    # ④ 自动编号 + 题注域 + 更新目录（本次项目要求）
    python scripts/apply_format.py 待排版文档.docx --spec spec.json -o 结果.docx \
        --number-headings --number-captions --caption-style center-bold --refresh-fields

行为说明（重要）
----
    * 输出为**新文件**，原文档不被修改。
    * 默认 **scope=after-toc**：目录域之前（封面、目录本身）**原样保留**。
    * 排版是**覆盖式**的：会清掉段落上与规范冲突的直接格式（字体/字号/加粗/
      颜色），这样样式才能真正生效。
    * **不会**动正文内容、图片、表格结构；会保住分节符与自动编号。
    * `--number-headings` 会**删掉标题上手工打的编号**（否则会和自动编号重复）；
      `--number-captions` 会把题注与正文引用改写成域，段落结构复杂时自动跳过。
    * `--refresh-fields` 用 WPS/Word COM 真正刷新目录；不可用时自动退回
      "在 settings.xml 置 updateFields"。
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

from _lib import profile as P          # noqa: E402
from _lib import writer as WR          # noqa: E402
from _lib import autonum as A          # noqa: E402
from _lib import convert as C          # noqa: E402


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="按格式规范对技术文档排版")
    ap.add_argument("target", help="待排版的技术文档（.docx / .doc）")
    ap.add_argument("--spec", help="第一步生成的规范 JSON")
    ap.add_argument("--source", help="格式源文档（给了它就现场识别，无需 spec）")
    ap.add_argument("--kind", choices=["document", "template"], default="document",
                    help="配合 --source 使用：document=逆向提取 / template=模板样式表")
    ap.add_argument("--map", default="", help="template 模式下的 角色=样式名 映射")
    ap.add_argument("--snap", action="store_true", help="识别时吸附到标准档位")
    ap.add_argument("--no-clamp", action="store_true",
                    help="识别时不归整超出合理范围的脏数据")
    ap.add_argument("-o", "--out", required=True, help="输出的排版结果 .docx")
    ap.add_argument("--prefix", default="RF", help="生成样式的 ID 前缀（默认 RF）")
    ap.add_argument("--roles", default="", help="只套用指定角色，逗号分隔；默认全部")
    ap.add_argument("--no-strip", action="store_true",
                    help="不清除源文档直接格式（默认清除）")
    ap.add_argument("--scope", choices=["from-toc", "after-toc", "all"],
                    default="from-toc",
                    help="from-toc=目录及其之后都调整，目录以前不动（默认）；"
                         "after-toc=只调整目录之后；all=全文")
    ap.add_argument("--toc-style", choices=["template", "body-like", "keep"],
                    default="template",
                    help="目录样式：template=按模板分级格式（默认）；"
                         "body-like=对齐正文（字体/字号/行距取正文、首行无缩进）；"
                         "keep=不动")
    ap.add_argument("--no-normalize-images", action="store_true",
                    help="不做图片规范化（默认把浮动图片转为嵌入式，含图段落居中且无缩进）")
    ap.add_argument("--no-chapter-section-breaks", action="store_true",
                    help="不在每章前插入分节符（默认每个一级标题前插入分节符/下一页）")
    ap.add_argument("--no-prune-styles", action="store_true",
                    help="不清理无用样式（默认删除没有被任何地方引用的样式）")
    ap.add_argument("--no-fix-units", action="store_true",
                    help="不做单位上标补正（默认把 m2/m3/km2 等改成 m² / m³）")
    ap.add_argument("--no-copy-list-numbering", action="store_true",
                    help="不从格式源补回列表自动编号（默认会补：目标文档常丢编号）")
    ap.add_argument("--clean-pre-toc", action="store_true",
                    help="连目录以前的连用分节符/分页设置一起清"
                         "（默认不动目录以前：那是素材自带的版式）")
    ap.add_argument("--no-drop-stale-toc", action="store_true",
                    help="不清理「目录标题与目录域之间」残留的手动目录条目")
    ap.add_argument("--no-align-emphasis", action="store_true",
                    help="不按格式源逐段还原加粗/斜体"
                         "（默认还原：加粗往往是语义，不应一律取众数）")
    ap.add_argument("--toc-indent", type=float, default=2.0,
                    help="目录每级递增的『文本之前』缩进字符数（默认 2；1 级为 0）")
    ap.add_argument("--en-font", default="Times New Roman",
                    help="数字与符号的西文字体（默认 Times New Roman；传空字符串可关闭）")
    ap.add_argument("--number-headings", action="store_true",
                    help="章节标题自动编号（第X章 / X.X / X.X.X），并删掉手打编号")
    ap.add_argument("--page-number-from-body", action="store_true",
                    help="页码从正文（第一章）第一页起算（start=1）；默认不干预")
    ap.add_argument("--body-align", default="",
                    choices=["", "both", "left", "center", "right"],
                    help="强制正文对齐方式（默认空=沿用识别结果）；"
                         "传 both 即「正文必须两端对齐」")
    ap.add_argument("--number-captions", action="store_true",
                    help="题注自动编号（SEQ 域）并把正文引用改成 REF 域")
    ap.add_argument("--caption-style", choices=["center-bold", "keep"],
                    default="center-bold",
                    help="题注格式：center-bold=无首行缩进+居中+加粗（默认）；keep=沿用识别结果")
    ap.add_argument("--no-update-fields", action="store_true",
                    help="不在 settings.xml 里置 updateFields")
    ap.add_argument("--no-refresh-fields", action="store_true",
                    help="不用 Office COM 刷新目录（默认会刷新）")
    ap.add_argument("--refresh-fields", action="store_true",
                    help="显式声明刷新目录（默认即开启，此参数只为写法自然）")
    ap.add_argument("--cover-mode", choices=["preserve", "template"],
                    default="preserve",
                    help="封面处理：preserve=不改封面版式并另存封面样式（默认）；"
                         "template=用模板封面分部的格式重排目标封面")
    ap.add_argument("--no-cover-styles", action="store_true",
                    help="保留封面时不再把封面各段另存为「封面_标题1」等样式")
    ap.add_argument("--no-apply-page-setup", action="store_true",
                    help="不套用规范里的纸张/页边距/页眉页脚距/装订线")
    ap.add_argument("--no-apply-header-footer", action="store_true",
                    help="不套用规范里的页眉页脚（奇偶页/首页/页码域/下划线）")
    ap.add_argument("--no-apply-table-format", action="store_true",
                    help="不套用规范里的表格边框/对齐/表头重复等表格级格式")
    ap.add_argument("--table-style", choices=["template", "three-line", "keep"],
                    default="template",
                    help="表格级格式：template=按模板；three-line=强制三线表；keep=不动")
    ap.add_argument("--header-odd-text", default=None,
                    help="替换奇数页页眉中的文字（不传则沿用模板文字）")
    ap.add_argument("--header-even-text", default=None,
                    help="替换偶数页页眉中的文字（不传则沿用模板文字）")
    ap.add_argument("--caption-chapter", choices=["auto", "literal"],
                    default="auto",
                    help="题注章号：auto=用 STYLEREF 域自动更新（默认，"
                         "要求标题自动编号且非篇/章两级结构）；"
                         "literal=写入当前章号固定值（兼容篇/章结构）")
    args = ap.parse_args(argv)

    if not args.spec and not args.source:
        ap.error("必须提供 --spec 或 --source 之一")

    if args.spec:
        with open(args.spec, "r", encoding="utf-8") as f:
            spec = json.load(f)
        origin = args.spec
    else:
        src = C.ensure_docx(args.source)
        if args.kind == "template":
            from extract_format import parse_map
            spec = P.profile_template(src, role_style=parse_map(args.map),
                                      snap=args.snap, clamp=not args.no_clamp)
        else:
            spec = P.profile_document(src, snap=args.snap,
                                      clamp=not args.no_clamp)
        origin = args.source

    P.enforce_caption_style(spec, args.caption_style)
    P.enforce_toc_style(spec, "body-like" if args.toc_style == "body-like" else "keep")
    P.enforce_en_font(spec, args.en_font)
    # 用户口径："正文文本必须是两端对齐" —— 用 --body-align both 强制，不看识别结果
    if args.body_align:
        _body = (spec.get("roles") or {}).get("正文")
        if _body is not None:
            _old = _body.get("align")
            _body["align"] = args.body_align
            try:                       # describe 只是给人看的，改了要对上
                _body["describe"] = P._to_parafmt(_body).describe()
            except Exception:
                _body.pop("describe", None)
            print("已强制正文对齐 = %s（原识别为 %s）" % (args.body_align, _old or "未指定"))
    body_spec = (spec.get("roles") or {}).get("正文") or {}
    only = [r.strip() for r in args.roles.replace("，", ",").split(",") if r.strip()] or None
    target = C.ensure_docx(args.target)

    # 把**生效后的规范**落盘：命令行可能改过规范（如强制题注格式），
    # 校验必须拿同一份来比，否则会出现"期望 否、实际 是"这种假性不合规。
    eff_spec = os.path.splitext(os.path.abspath(args.out))[0] + ".spec.json"
    try:
        with open(eff_spec, "w", encoding="utf-8") as f:
            json.dump(spec, f, ensure_ascii=False, indent=2)
    except OSError:
        eff_spec = origin

    print("=" * 92)
    print("按规范排版")
    print("  规范来源：%s" % origin)
    print("  待排版文档：%s" % os.path.basename(target))
    print("  范围：%s    题注格式：%s    目录样式：%s"
          % (args.scope, args.caption_style, args.toc_style))
    print("=" * 92)

    res = WR.apply_spec(spec, target, args.out, prefix=args.prefix,
                        only_roles=only, strip=not args.no_strip,
                        scope=args.scope,
                        number_headings=args.number_headings,
                        number_captions=args.number_captions,
                        update_fields=not args.no_update_fields,
                        toc_style=args.toc_style,
                        normalize_images=not args.no_normalize_images,
                        chapter_section_breaks=not args.no_chapter_section_breaks,
                        prune_styles=not args.no_prune_styles,
                        fix_units=not args.no_fix_units,
                        copy_list_numbering=not args.no_copy_list_numbering,
                        align_emphasis=not args.no_align_emphasis,
                        drop_stale_toc=not args.no_drop_stale_toc,
                        clean_pre_toc=args.clean_pre_toc,
                        page_number_from_body=args.page_number_from_body,
                        toc_indent_chars=args.toc_indent,
                        cover_mode=args.cover_mode,
                        capture_cover_styles=not args.no_cover_styles,
                        apply_page_setup=not args.no_apply_page_setup,
                        apply_header_footer=not args.no_apply_header_footer,
                        apply_table_format=not args.no_apply_table_format,
                        table_style=args.table_style,
                        header_odd_text=args.header_odd_text,
                        header_even_text=args.header_even_text,
                        caption_chapter=args.caption_chapter)

    print("%-10s %-18s %8s   %s" % ("角色", "目标样式", "套用段数", "规范"))
    print("-" * 92)
    for role, info in res["role_style"].items():
        print("%-10s %-18s %8d   %s"
              % (role, info["style_name"], res["applied"].get(role, 0),
                 info.get("describe", "")))
    print("-" * 92)
    b, a = res["structure_before"], res["structure_after"]
    print("合计套用 %d 段" % res["applied_total"])
    print("结构保留：段落 %d→%d  表格 %d→%d  图片 %d→%d"
          % (b["paragraphs"], a["paragraphs"], b["tables"], a["tables"],
             b["images"], a["images"]))

    img = res.get("images") or {}
    if img.get("paragraphs"):
        print("-" * 92)
        print("图片规范化：含图段落 %d 段（居中、无首行缩进）；"
              "浮动转嵌入式 VML %d 张 / DrawingML %d 张"
              % (img.get("paragraphs", 0), img.get("vml_converted", 0),
                 img.get("drawing_converted", 0)))

    ln = res.get("list_numbering") or {}
    if ln.get("applied"):
        print("列表编号补回：%d 段（格式源有自动编号、目标文档丢失的）" % ln["applied"])
        for s in (ln.get("samples") or [])[:6]:
            print("    · %s" % s)
    uni = ln.get("unify") or {}
    if uni.get("adopted"):
        print("编号机制统一：%d 段手打编号并入同一个自动编号列表（列表起点已同步）"
              % uni["adopted"])
        for s in (uni.get("samples") or [])[:6]:
            print("    · %s" % s)

    un = res.get("units") or {}
    if un.get("fixed"):
        print("单位上标补正：%d 处（m2/km2/m3 等改成上标），涉及 %d 段"
              % (un["fixed"], un.get("paragraphs", 0)))
    _sub = un.get("subscript") or {}
    if _sub.get("fixed"):
        print("地层代号下标：%d 处（J3g → J₃g 这类年代数字改成下标），涉及 %d 段"
              % (_sub["fixed"], _sub.get("paragraphs", 0)))
        for s in (_sub.get("samples") or [])[:4]:
            print("    · %s" % s)

    st = res.get("stale_toc") or {}
    if st.get("removed"):
        print("残留目录条目清理：删掉 %d 行（目录标题与目录域之间遗留的手工目录）"
              % st["removed"])
        for s in (st.get("texts") or [])[:6]:
            print("    · %s" % s)

    em = res.get("emphasis") or {}
    if em:
        print("强调逐段还原：加粗 %d 段、斜体 %d 段"
              "（按格式源该段真实的加粗，不一律取众数）"
              % (em.get("bold", 0), em.get("italic", 0)))

    sec = res.get("sections") or {}
    if sec.get("inserted") or sec.get("error") or sec.get("deduped"):
        print("-" * 92)
        if sec.get("error"):
            print("！章节分节：%s" % sec["error"])
        else:
            print("章节分节：新插入 %d 处，%d 处本已是分节处跳过%s%s"
                  % (sec.get("inserted", 0), sec.get("skipped", 0),
                     ("，去掉 %d 处连用分节符" % sec["deduped"])
                     if sec.get("deduped") else "",
                     ("，清掉 %d 处与分节符连用的分页设置（只保留分节符）"
                      % sec["page_breaks_removed"])
                     if sec.get("page_breaks_removed") else ""))
            if sec.get("pgnum_reset"):
                print("  页码：已清除 %d 处手工起始页码，改由 Word 连续编号"
                      "（分节边界变了，原起始值会失效）" % sec["pgnum_reset"])
            if sec.get("page_breaks_left"):
                print("  ！警告：仍有 %d 处分页设置紧邻分节符：%s"
                      % (len(sec["page_breaks_left"]),
                         "；".join("%s@%d" % (a[1], a[0])
                                   for a in sec["page_breaks_left"][:6])))
            if sec.get("pre_toc_left"):
                print("  目录以前另有 %d 处同类设置：按『目录以前不变化』的要求"
                      "只报不改" % len(sec["pre_toc_left"]))

    pr = res.get("styles_pruned") or {}
    if pr.get("removed") or pr.get("still_referenced"):
        print("样式清理：删除无用样式 %d 个，保留 %d 个（示例：%s）"
              % (pr.get("removed", 0), pr.get("kept", 0),
                 "、".join(pr.get("samples", []))))
        if pr.get("still_referenced"):
            print("  ！警告：以下样式仍被引用却被删除，请检查：%s"
                  % "、".join(pr["still_referenced"]))

    num = res.get("numbering") or {}
    if num:
        print("-" * 92)
        print("章节自动编号（绑定到样式；正文里手打的编号已删除）：")
        for role, st in num.items():
            tail = ""
            if st["stripped"]:
                tail = "，已删除 %d 段手打编号" % st["stripped"]
            elif not st.get("skipped"):
                tail = "（标题上本就没有手打编号）"
            if st.get("skipped"):
                tail += "（%d 段因结构复杂跳过）" % st["skipped"]
            print("  %-10s 级别 %d  列表 %d%s" % (role, st["ilvl"], st["numId"], tail))
    cap = res.get("captions") or {}
    if cap:
        print("-" * 92)
        if cap.get("error"):
            print("！题注自动编号未执行：%s" % cap["error"])
        else:
            print("题注自动编号：改写 %d 条题注（%s）"
                  % (len(cap.get("captions", [])),
                     "上级编号+序号均为自动域" if cap.get("chapter_field")
                     else "序号为自动域、上级编号为固定值"))
            for c in (cap.get("captions") or [])[:20]:
                print("  %s 原编号 %-6s -> 书签 %s   %s"
                      % (c["kind"], c["orig_no"], c["bookmark"], c["text"]))
            refs = cap.get("refs") or []
            print("正文交叉引用：改写 %d 处为域（标签＋章号域＋REF 序号书签）"
                  % len(refs))
            for r in refs[:20]:
                print("  %-10s -> %s" % (r["ref"], r["bookmark"]))
            for s in (cap.get("skipped") or [])[:10]:
                print("  ! 跳过：%s（%s）" % (s["text"], s["why"]))
            um = cap.get("unmatched") or []
            if um:
                print("  ！以下文本看起来像题注引用，但没有对应题注，未改写（共 %d 段）：" % len(um))
                for u in um[:10]:
                    print("     %s  ← %s" % ("、".join(u["refs"]), u["text"]))

    if res.get("uncovered_roles"):
        print("未覆盖（目标文档里识别到、规范里没有该角色，已保持原样）：%s"
              % "、".join("%s×%d" % (k, v) for k, v in
                          sorted(res["uncovered_roles"].items(), key=lambda x: -x[1])))
    if res.get("textbox_paras"):
        print("未覆盖（文本框/图内标注）：%d 段 —— 设计如此，避免覆盖图内文字"
              % res["textbox_paras"])
    if args.no_strip:
        print("注意：本次未清除源文档直接格式（--no-strip），样式可能被直接格式覆盖。")
    for w in res["warnings"]:
        print("！%s" % w)
    parts = res.get("parts") or {}
    if (parts.get("header_footer") or {}).get("parts"):
        print("页眉页脚：生成 %d 个部件，应用到正文起 %d 个节"
              % (parts["header_footer"].get("parts", 0),
                 parts["header_footer"].get("sections", 0)))
    if (parts.get("cover") or {}).get("paragraphs"):
        if parts["cover"].get("mode") == "template":
            print("封面：已按范本封面样式重排 %d 段（%d 个样式）"
                  % (parts["cover"].get("paragraphs", 0),
                     parts["cover"].get("styles", 0)))
        else:
            print("封面：保留原版式并另存 %d 个样式（%d 段）"
                  % (parts["cover"].get("styles", 0),
                     parts["cover"].get("paragraphs", 0)))
    if (parts.get("tables") or {}).get("formatted"):
        print("表格级格式：已套用 %d 个表格（%s）"
              % (parts["tables"]["formatted"], parts["tables"].get("style", "")))
    print("-" * 92)
    print("排版结果：%s" % res["output"])

    if not args.no_refresh_fields and not args.no_update_fields:
        print("-" * 92)
        print("刷新目录与域（WPS/Word COM）…")
        # toc_style=keep —— 用户口径是"目录格式原样不动，最后更新一次目录就行"。
        # 所以刷新时**不要把正文格式刷到目录 Range 上**（toc_font=None），
        # 刷新后也**不要重写 toc 样式定义**（sync_toc=False），否则目录又被改了。
        _keep_toc = (args.toc_style == "keep")
        # 刷新前先把目录条目的直接格式存下来：真实报告的目录制表位/字体/字号
        # 就写在直接格式里，WPS 重建目录会把它们清掉，必须写完场再写回去。
        try:
            _toc_snap = A.snapshot_toc_format(A.DocxPackage(res["output"]))
        except Exception as _e:
            _toc_snap = {}
            print("  ！记录目录直接格式失败（%s），目录可能与原样有出入" % _e)
        rr = A.refresh_fields_via_com(
            res["output"],
            toc_font=(None if _keep_toc else body_spec),
            passes=3)
        if rr.get("ok"):
            print("  已刷新：引擎 %s，域更新 %s 轮 → 更新目录 %s 个 → "
                  "目录段落按正文格式刷新 %s 段（目录更新后不再更新域）"
                  % (rr.get("engine"), rr.get("passes"), rr.get("toc_count"),
                     rr.get("toc_paragraphs_formatted")))
            print("-" * 92)
            print("页码检查：全文共 %s 页" % rr.get("pages"))
            if rr.get("toc_sample"):
                print("  目录页码抽样（条目 … 页码）：")
                for line in rr["toc_sample"]:
                    print("    " + line[:78])
            fin = A.finalize_after_refresh(res["output"], spec=spec,
                                           toc_indent_chars=args.toc_indent,
                                           sync_toc=not _keep_toc,
                                           toc_snapshot=_toc_snap)
            _tt = (fin or {}).get("toc_restored") or {}
            if _tt.get("paragraphs"):
                print("  已把 %d 个目录条目的直接格式（制表位/字体/字号）原样写回，"
                      "目录格式与刷新前一致" % _tt["paragraphs"])
            if _keep_toc:
                print("  已关闭 updateFields（目录格式保持原样，未重写 toc 样式定义）")
            else:
                print("  已重写目录样式定义并关闭 updateFields"
                      "（WPS 更新目录时会把 toc 样式改回默认，必须再写一次）")
        else:
            print("  ！未能自动刷新（%s）" % rr.get("error"))
            print("  已改为在 settings.xml 置 updateFields —— 用 WPS/Word 打开时会自动更新域。")
            print("  （也可以打开后按 Ctrl+A 再按 F9，连按两次手动更新）")

    # 交叉引用与题注一起写在刷新之前；刷新阶段连做多轮让引用收敛，
    # 最后关闭 updateFields。见 autonum.refresh_fields_via_com / finalize_after_refresh。

    print("生效规范（可直接用于校验/复跑）：%s" % eff_spec)
    print("校验：python scripts/verify_format.py \"%s\" --spec \"%s\" --before \"%s\""
          % (res["output"], eff_spec, target))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
