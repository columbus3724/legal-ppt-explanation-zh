# -*- coding: utf-8 -*-
"""由 probe.json 生成页码映射表骨架（五级编号 + 课件章节编号 + 涉及法条列）。

用法：
    python new_mapping.py <run目录>/01_parsed/probe.json [--out <run目录>/01_parsed/页码映射表.md]

生成的是内部工作骨架：讲解单元归并、涉及法条与处理决定由主 agent 填写；
空白页、隐藏页、同构页组已按 R8/R9/R6 预登记。
"""
import argparse
import json
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("probe")
    ap.add_argument("--out", default=None)
    args = ap.parse_args()
    probe_path = Path(args.probe)
    r = json.loads(probe_path.read_text(encoding="utf-8"))
    out = Path(args.out) if args.out else probe_path.parent / "页码映射表.md"

    chapters = {c["slide"]: c["title"] for c in r["chapters"]}
    blanks = set(r["blank_slides"])
    hidden = set(r["hidden_slides"])
    src = Path(r["file"]).name

    lines = ["# 页码映射表", "",
             f"源文件：{src}｜总页数：{r['slide_count']}｜页序来源：{r['order_source']}", "",
             "## A. 讲解单元映射（待主 agent 归并单元并补涉及法条）", "",
             "| 讲解单元 | 源文件 | PDF 物理页 | 原课件页码 | 课件章节编号 | 逻辑幻灯片 | 涉及法条 | 处理 | 备注 |",
             "| --- | --- | --- | --- | --- | --- | --- | --- | --- |"]
    for idx in range(1, r["slide_count"] + 1):
        note = []
        if idx in hidden:
            note.append("隐藏页：纳入并标注“讲解师补充”（R8）")
        if idx in blanks:
            note.append("空白页，省略（R9）")
        handle = "省略" if idx in blanks and idx not in hidden else "待归并"
        lines.append(f"| 待填 | {src} | {idx} | 待核 | {chapters.get(idx, '—')} | L{idx} | 待填 | {handle} | {'；'.join(note)} |")

    lines += ["", "## B. 省略登记", "", "| 位置 | 类型 | 省略理由 |", "| --- | --- | --- |"]
    for idx in sorted(blanks):
        lines.append(f"| 第 {idx} 页 | 空白页 | 仅含占位符或无正文（R9，如含独有实质信息须改判保留） |")
    lines += ["", "## C. 隐藏页登记", "", "| 页码 | 内容摘要 | 处理决定 | 标注方式 |", "| --- | --- | --- | --- |"]
    for idx in sorted(hidden):
        lines.append(f"| 第 {idx} 页 | 待填 | 纳入讲解 | 标注“讲解师补充、非课件讲授内容” |")
    if not hidden:
        lines.append("| — | 无隐藏页 | — | — |")
    lines += ["", "## D. 同构页组登记", "", "| 组 | 页码范围 | 归并方式 | 归并后位置 |", "| --- | --- | --- | --- |"]
    for i, g in enumerate(r["iso_groups"], start=1):
        lines.append(f"| G{i} | {'、'.join(map(str, g['slides']))} | 对照表 + 差异说明（R6，需人工确认） | 待填 |")
    if not r["iso_groups"]:
        lines.append("| — | 未自动检出，需人工复核标题模式 | — | — |")

    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"已生成 {out}。")


if __name__ == "__main__":
    main()
