# -*- coding: utf-8 -*-
"""
校验：排版结果是否真的符合规范，且没有把文档改坏。

用法
----
    python scripts/verify_format.py 排版结果.docx --spec spec.json
    python scripts/verify_format.py 排版结果.docx --spec spec.json \
        --before 待排版文档.docx --threshold 0.95

退出码
----
    0 = 通过    1 = 有问题（合规率低于阈值 / 有角色漏排 / 结构被破坏）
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

from _lib import verify as V          # noqa: E402
from _lib import convert as C         # noqa: E402
from _lib import profile as P         # noqa: E402


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="校验排版结果是否符合规范")
    ap.add_argument("docx", help="排版结果 .docx")
    ap.add_argument("--spec", required=True, help="规范 JSON")
    ap.add_argument("--before", help="排版前的文档（给了就做结构对比）")
    ap.add_argument("--threshold", type=float, default=0.95,
                    help="单个角色的合规率阈值（默认 0.95）")
    ap.add_argument("--scope", choices=["from-toc", "after-toc", "all"],
                    default="from-toc",
                    help="校验范围，应与套用时的 --scope 一致（默认 from-toc）")
    # ---- 下面三个必须与套用时一致，否则会拿"没强制过的规范"去比"强制过的成品" ----
    # 实测：套用阶段把题注强制成"居中加粗"、把正文强制成"两端对齐"，
    # 而校验仍拿原始识别结果比对 → 报出"图题注加粗×10、表题注加粗×8"这类**假性不合规**。
    ap.add_argument("--caption-style", choices=["center-bold", "keep"],
                    default="center-bold",
                    help="题注格式，必须与套用时一致（默认 center-bold）")
    ap.add_argument("--body-align", default="",
                    choices=["", "both", "left", "center", "right"],
                    help="强制正文对齐，必须与套用时一致（默认空=不强制）")
    ap.add_argument("--en-font", default="Times New Roman",
                    help="西文字体，必须与套用时一致")
    ap.add_argument("--skip-roles", default="",
                    help="不参与比对的角色，逗号分隔（toc_style=keep 时传"
                         "「目录条目,目录标题」—— 它们本来就被刻意保持原样）")
    ap.add_argument("--skip-parts", default="",
                    help="跳过的分部校验，逗号分隔：page_setup/header_footer/tables")
    ap.add_argument("--cover-mode", choices=["preserve", "template"],
                    default="preserve",
                    help="与套用时一致：preserve=封面未被改动，校验时跳过封面；"
                         "template=封面按范本重排，参与校验")
    ap.add_argument("--skip-numbering", default="",
                    help="跳过的编号检查，逗号分隔：headings/captions")
    ap.add_argument("--toc-style", choices=["template", "body-like", "keep"],
                    default="template",
                    help="与套用时一致：template=按模板分级格式（默认）；"
                         "body-like=对齐正文；keep=原样保留")
    ap.add_argument("--caption-chapter", choices=["auto", "literal"],
                    default="auto",
                    help="与套用时一致：auto=检查题注章号自动域；literal=章号为固定值")
    ap.add_argument("--json", help="把校验结果同时写成 JSON")
    args = ap.parse_args(argv)

    with open(args.spec, "r", encoding="utf-8") as f:
        spec = json.load(f)

    # 与 apply_format 用**同一套强制**，保证"比的规范"就是"套的规范"
    P.enforce_caption_style(spec, args.caption_style)
    if args.toc_style == "body-like":
        P.enforce_toc_style(spec, "body-like")
    P.enforce_en_font(spec, args.en_font)
    if args.body_align:
        _body = (spec.get("roles") or {}).get("正文")
        if _body is not None:
            _body["align"] = args.body_align
            try:
                _body["describe"] = P._to_parafmt(_body).describe()
            except Exception:
                _body.pop("describe", None)

    skip = tuple(r.strip() for r in args.skip_roles.replace("，", ",").split(",")
                 if r.strip())
    skip_parts = tuple(r.strip() for r in args.skip_parts.replace("，", ",").split(",")
                       if r.strip())
    skip_numbering = tuple(r.strip() for r in args.skip_numbering.replace("，", ",").split(",")
                           if r.strip())

    doc = C.ensure_docx(args.docx)
    before = C.ensure_docx(args.before) if args.before else None

    rep = V.verify(spec, doc, before=before, threshold=args.threshold,
                   scope=args.scope, skip_roles=skip, skip_parts=skip_parts,
                   cover_mode=args.cover_mode,
                   skip_numbering=skip_numbering,
                   caption_chapter=args.caption_chapter)
    for line in V.format_report(rep):
        print(line)

    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(rep, f, ensure_ascii=False, indent=2)
        print("\n校验明细已写入：%s" % os.path.abspath(args.json))

    return 0 if rep["passed"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
