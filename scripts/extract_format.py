# -*- coding: utf-8 -*-
"""
第一步：识别格式源文档的各结构角色格式 → spec.json

用法
----
    # ① 从"一份已经排好版的文档"逆向提取（本 skill 的核心能力）
    python scripts/extract_format.py 已排版报告.docx -o spec.json

    # ② 从"范本模板"的样式表提取（模板里有规范样式时更权威）
    python scripts/extract_format.py 技术报告模板1.docx --kind template -o spec.json

    # ③ 模板样式名不是默认那套时，自己指定映射
    python scripts/extract_format.py 模板.docx --kind template \
        --map "正文=我的正文,一级标题=标题1,表格文字=表内文字" -o spec.json

    # ④ 源文档格式零碎、想吸附到标准档位
    python scripts/extract_format.py 乱格式.docx --snap -o spec.json

输出
----
    * spec.json —— 规范文件（纯文本，可人工编辑后再执行第二步）
    * 终端打印"角色 → 字体/字号/加粗/行距/缩进/段前后/对齐"对照表 + 一致性证据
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
from _lib import convert as C          # noqa: E402


def parse_map(s: str) -> dict:
    out = {}
    if not s:
        return out
    for item in s.replace("；", ",").replace(";", ",").split(","):
        item = item.strip()
        if not item:
            continue
        if "=" not in item:
            raise SystemExit("--map 格式应为 角色=样式名，收到：%s" % item)
        k, v = item.split("=", 1)
        out[k.strip()] = v.strip()
    return out


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        description="识别格式源文档的各结构角色格式，生成规范 JSON")
    ap.add_argument("source", help="格式源文档（.docx / .doc）")
    ap.add_argument("-o", "--out", required=True, help="输出的规范 JSON 路径")
    ap.add_argument("--kind", choices=["document", "template"], default="document",
                    help="document=从已排版文档逆向提取（默认）；template=从模板样式表提取")
    ap.add_argument("--map", default="", help="template 模式下的 角色=样式名 映射")
    ap.add_argument("--snap", action="store_true",
                    help="把字号/行距/间距吸附到标准档位")
    ap.add_argument("--no-clamp", action="store_true",
                    help="不归整超出合理范围的脏数据（如首行缩进 200 字符），只标注")
    ap.add_argument("--min-samples", type=int, default=1,
                    help="某角色至少多少段才纳入规范（默认 1）")
    ap.add_argument("--no-supplements", action="store_true",
                    help="不合并补充要求；只用范本里实际识别到的格式")
    ap.add_argument("--quiet", action="store_true", help="只输出文件路径")
    args = ap.parse_args(argv)

    src = C.ensure_docx(args.source)
    if src != os.path.abspath(args.source) and not args.quiet:
        print("[转换] %s -> %s" % (os.path.basename(args.source), os.path.basename(src)))

    if args.kind == "template":
        spec = P.profile_template(src, role_style=parse_map(args.map),
                                  snap=args.snap, clamp=not args.no_clamp,
                                  supplements=not args.no_supplements)
    else:
        spec = P.profile_document(src, snap=args.snap, min_samples=args.min_samples,
                                  clamp=not args.no_clamp,
                                  supplements=not args.no_supplements)

    spec["source"]["origin_path"] = os.path.abspath(args.source)

    out = os.path.abspath(args.out)
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        json.dump(spec, f, ensure_ascii=False, indent=2)

    if args.quiet:
        print(out)
        return 0

    st = spec["source"]["structure"]
    print("=" * 96)
    print("格式识别结果 —— 来源：%s（%s模式）" % (
        os.path.basename(spec["source"]["path"]),
        "范本模板" if args.kind == "template" else "已排版文档逆向"))
    print("源文档规模：%d 段 / %d 表 / %d 图    正文基准字号：%s 磅"
          % (st["paragraphs"], st["tables"], st["images"], spec.get("base_size_pt")))
    print("=" * 96)
    rows = P.format_table(spec)
    if not rows:
        print("！未识别出任何角色。请确认源文档有可识别的标题/正文结构。")
    else:
        head = ("角色", "段数", "中文字体", "字号", "加粗", "行距", "缩进", "段前/后", "对齐")
        widths = [10, 6, 12, 12, 6, 10, 12, 12, 6]
        print("".join(h.ljust(w) for h, w in zip(head, widths)))
        print("-" * 96)
        for r in rows:
            print("".join(str(c).ljust(w) for c, w in zip(r, widths)))
    print("-" * 96)

    # 脏数据归整明细：必须逐条可见，不能"悄悄改了"
    if spec.get("adjustments"):
        print("源文档脏数据（已%s）：" % ("归整" if spec.get("clamp") else "标注未改"))
        for a in spec["adjustments"]:
            print("  · %-8s %-24s %s → %s（%s）"
                  % (a["role"], a["key"], a["from"],
                     a.get("to") if "to" in a else "未改", a["reason"]))
        print("-" * 96)

    # 声明覆盖率：只是信息，**不代表不一致** —— 未声明的段落按 Word 默认值处理，
    # 全篇都未声明（0%）反而是最一致的情况，所以只在 0% < 覆盖率 < 60% 时提示。
    # 真正的不一致由 spec.warnings 报出。
    low = []
    for role, d in spec.get("roles", {}).items():
        for k, v in (d.get("coverage") or {}).items():
            if v is not None and 0 < v < 0.6:
                low.append((role, k, v))
    if low:
        print("声明覆盖率提示（这些维度只有部分段落显式声明，其余按 Word 默认值处理；"
              "不等于格式不统一）：")
        for role, k, v in low:
            print("  · %-8s %-24s 仅 %.0f%% 显式声明" % (role, k, v * 100))
    for w in spec.get("warnings", []):
        print("！%s" % w)
    print("-" * 96)
    print("规范已写入：%s" % out)
    print("下一步：python scripts/apply_format.py 待排版文档.docx --spec \"%s\" -o 排版结果.docx" % out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
