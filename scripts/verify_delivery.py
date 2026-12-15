# -*- coding: utf-8 -*-
r"""交付物双向核验与实物统计（讲义 Markdown + 自包含 HTML）。

用法：
    python verify_delivery.py <讲义.md> [--html <讲义.html>] [--out <核验报告.md>] [--max-paragraph 400]

核验两类方向：
  1. 正向：正文中每个图片引用都指向存在的本地文件（SVG 另做 XML 校验），
     HTML 无外部资源，目录项与锚点一致，块标记与图片数量在 Markdown/HTML 间一致。
  2. 反向：正文声称“重绘/依原页图形重建/见下图/下表/图例表”的地方，
     同一小节内必须真有对应的重绘图引用、图片引用或表格；自述“未出图”会被标出。
同时从实物文件重新统计图片、重绘 SVG、法条块、关键判断块、原句块、案例块等数量，
写入标准输出与 --out 报告，供交付说明、验收记录直接引用。
"""
import argparse
import json
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

IMG_RE = re.compile(r"!\[([^\]]*)\]\(([^)]+)\)")
REDRAW_CLAIM = re.compile(
    r"依知识点重绘|重绘为|重绘成|重画为|另绘|另行绘制|绘为[^，。\n]{0,12}SVG|"
    r"重建为[^，。\n]{0,12}SVG|SVG\s*重绘|依原页图形重建"
)
REDRAW_EXEMPT = re.compile(r"文字重建|无需重绘|不需重绘|原图[^。\n]{0,10}清晰|不重绘")
FIGURE_CLAIM = re.compile(r"(?:如下|见下|下|见上|如)图|图示如下|如图所示|见附图")
TABLE_CLAIM = re.compile(r"如下表|见下表|下表|图例表|对照表如下|如下对照表")
NEGATIVE_CLAIM = re.compile(
    r"(?:未|没有|尚未|无)(?:另行)?(?:创建|生成|绘制|出图|制作|配|另附)[^。\n]{0,16}"
    r"(?:SVG|重绘|图|表)"
)
CLAIM_NEG_NEAR = re.compile(r"(无需|不需|不用|没有|未|缺|删除|不再|并非)")


def strip_comments(text):
    return re.sub(r"<!--.*?-->", "", text, flags=re.S)


def strip_code_fences(text):
    return re.sub(r"(?ms)^```.*?^```[^\n]*$", "", text)


def md_stats(text):
    clean = strip_code_fences(strip_comments(text))
    lines = clean.splitlines()
    quotes = {"quote": 0, "law": 0, "key": 0, "case": 0}
    tables = 0
    i, n = 0, len(lines)
    in_code = False
    while i < n:
        line = lines[i]
        if line.strip().startswith("```"):
            in_code = not in_code
            i += 1
            continue
        if in_code:
            i += 1
            continue
        if line.lstrip().startswith(">"):
            first = line.lstrip()[1:].strip()
            m = re.match(r"^\[!(QUOTE|LAW|KEY|CASE)\]$", first)
            quotes[m.group(1).lower() if m else "quote"] += 1
            i += 1
            while i < n and lines[i].lstrip().startswith(">"):
                i += 1
            continue
        if line.strip().startswith("|"):
            tables += 1
            i += 1
            while i < n and lines[i].strip().startswith("|"):
                i += 1
            continue
        i += 1
    imgs = IMG_RE.findall(clean)
    h2 = [l for l in lines if re.match(r"^##\s+", l)]
    def _is_path(p, sub):
        q = p.replace("\\", "/")
        return q.startswith(sub) or ("/" + sub) in q
    return {
        "units": sum(1 for l in h2 if re.match(r"^##\s+单元", l)),
        "h2": len(h2),
        "h3": sum(1 for l in lines if re.match(r"^###\s+", l)),
        "h4": sum(1 for l in lines if re.match(r"^####\s+", l)),
        "images_total": len(imgs),
        "page_images": sum(1 for _, p in imgs if _is_path(p, "pages/")),
        "figure_images": sum(1 for _, p in imgs if _is_path(p, "figs/")),
        "svg_images": sum(1 for _, p in imgs if p.lower().split("?")[0].endswith(".svg")),
        "tables": tables,
        "law_blocks": quotes["law"],
        "key_blocks": quotes["key"],
        "quote_blocks": quotes["quote"],
        "case_blocks": quotes["case"],
        "terms": len(re.findall(r"==[^=\n]+==", clean)),
    }


def html_stats(text):
    body = re.sub(r"(?s)<style.*?</style>", "", text)
    body = re.sub(r"(?s)<script.*?</script>", "", body)
    return {
        "units": len(re.findall(r'<h2 class="unit"', body)),
        "h2": len(re.findall(r"<h2\b", body)),
        "h3": len(re.findall(r"<h3\b", body)),
        "h4": len(re.findall(r"<h4\b", body)),
        "images_total": len(re.findall(r"<img\b", body)),
        "svg_images": len(re.findall(r'<img[^>]+src="data:image/svg\+xml', body)),
        "tables": len(re.findall(r"<table\b", body)),
        "law_blocks": len(re.findall(r'<blockquote class="law"', body)),
        "key_blocks": len(re.findall(r'<blockquote class="key"', body)),
        "quote_blocks": len(re.findall(r'<blockquote class="quote"', body)),
        "case_blocks": len(re.findall(r'<div class="case"', body)),
        "terms": len(re.findall(r'<mark class="term"', body)),
        "toc_items": len(re.findall(r'<li class="toc-l[23]"><a href="#sec-\d+">', body)),
        "anchors": len(re.findall(r'id="sec-\d+"', body)),
    }


def check_md_claims(text, errors, warnings):
    clean = strip_code_fences(strip_comments(text))
    lines = clean.splitlines()
    unit_marks = [i for i, l in enumerate(lines) if re.match(r"^##\s+", l)]

    # 反向核验：声称重绘/重建 → 同一单元内必须有重绘图引用；声称见图/见表 → 同单元有图/表
    unit_has_image, unit_has_figure, unit_has_table = {}, {}, {}
    unit_for = {}
    for idx, start in enumerate(unit_marks):
        end = unit_marks[idx + 1] if idx + 1 < len(unit_marks) else len(lines)
        for ln in range(start, end):
            unit_for[ln] = start
        seg = "\n".join(lines[start:end])
        imgs = IMG_RE.findall(seg)
        unit_has_image[start] = bool(imgs)
        unit_has_figure[start] = any(
            p.replace("\\", "/").startswith("figs/") or "/figs/" in p.replace("\\", "/")
            or "重绘" in alt for alt, p in imgs)
        unit_has_table[start] = any(l.strip().startswith("|") for l in lines[start:end])

    for ln, line in enumerate(lines):
        if not line.strip() or line.lstrip().startswith(("#", "|", ">")):
            continue
        u = unit_for.get(ln)
        if u is None:
            continue

        if NEGATIVE_CLAIM.search(line) and not re.search(r"存疑|待核", "\n".join(lines[u:ln + 1][-8:])):
            warnings.append(f"第 {ln + 1} 行自述“未出图/未创建”：{line.strip()[:80]}（若原图需按 R18 重绘，须补图）")

        for m in REDRAW_CLAIM.finditer(line):
            if REDRAW_EXEMPT.search(line):
                continue
            if CLAIM_NEG_NEAR.search(line[max(0, m.start() - 6):m.start()]):
                continue
            if not unit_has_figure.get(u, False):
                errors.append(
                    f"第 {ln + 1} 行声称重绘/依原页图形重建，但所属单元没有重绘图引用（figs/ 或 alt 含“重绘”）：{line.strip()[:90]}")

        if FIGURE_CLAIM.search(line):
            if not unit_has_image.get(u, False):
                errors.append(f"第 {ln + 1} 行声称“见图”，但所属单元没有任何图片引用：{line.strip()[:90]}")

        if TABLE_CLAIM.search(line):
            near = line
            if not CLAIM_NEG_NEAR.search(near):
                if not unit_has_table.get(u, False):
                    errors.append(f"第 {ln + 1} 行声称“见表/图例表”，但所属单元没有表格：{line.strip()[:90]}")


def check_images(text, md_path, errors, warnings):
    md_dir = md_path.parent
    referenced = set()
    for alt, rel in IMG_RE.findall(strip_code_fences(strip_comments(text))):
        if re.match(r"^https?://", rel):
            errors.append(f"图片使用外链，违反 HTML 自包含要求：{rel}")
            continue
        p = (md_dir / rel).resolve()
        referenced.add(p)
        if not p.exists():
            errors.append(f"图片引用指向不存在的文件：{rel}")
            continue
        if p.stat().st_size == 0:
            errors.append(f"图片文件为空：{rel}")
        if p.suffix.lower() == ".svg":
            try:
                root = ET.parse(p).getroot()
                if not root.tag.lower().endswith("svg"):
                    errors.append(f"SVG 根元素不是 <svg>：{rel}")
            except ET.ParseError as exc:
                errors.append(f"SVG XML 解析失败：{rel}（{exc}）")
    figs_dir = md_dir / "figs"
    if figs_dir.is_dir():
        for f in sorted(figs_dir.glob("*.svg")):
            if f.resolve() not in referenced:
                warnings.append(f"figs/ 下存在正文未引用的 SVG：{f.name}")
    return referenced


def check_paragraphs(text, max_len, warnings):
    clean = strip_code_fences(strip_comments(text))
    lines = clean.splitlines()
    i, n = 0, len(lines)
    while i < n:
        line = lines[i]
        if (not line.strip() or line.lstrip().startswith(("#", ">", "|", "-", "*", "+"))
                or re.match(r"^\s*\d+[.、]\s+", line) or line.strip().startswith("```")):
            i += 1
            continue
        buf = [line]
        start = i
        i += 1
        while i < n and lines[i].strip() and not re.match(
                r"^(#{1,4}\s|\s*>|\s*\||\s*([-*+]|\d+[.、])\s|\s*```|\s*<!--|\s*---\s*$)", lines[i]):
            buf.append(lines[i])
            i += 1
        para = "".join(x.strip() for x in buf)
        if len(para) > max_len:
            warnings.append(f"第 {start + 1} 行起正文段落约 {len(para)} 字（>{max_len}），建议按语义分段：{para[:60]}…")


def compare_stats(ms, hs, errors):
    keys = ["units", "h2", "h3", "h4", "images_total", "svg_images", "tables",
            "law_blocks", "key_blocks", "quote_blocks", "case_blocks", "terms"]
    labels = {
        "units": "讲解单元（h2 单元）", "h2": "h2 标题", "h3": "h3 小标题", "h4": "h4 小标题",
        "images_total": "图片总数", "svg_images": "内嵌 SVG 图", "tables": "表格",
        "law_blocks": "法条块", "key_blocks": "关键判断块", "quote_blocks": "课件原句块",
        "case_blocks": "案例块", "terms": "术语标记",
    }
    for k in keys:
        if ms[k] != hs[k]:
            errors.append(f"Markdown 与 HTML 数量不一致：{labels[k]} md={ms[k]} / html={hs[k]}")
    if hs["toc_items"] != hs["anchors"]:
        errors.append(f"HTML 目录项 {hs['toc_items']} 与锚点 {hs['anchors']} 不一致")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("md")
    ap.add_argument("--html", default=None)
    ap.add_argument("--out", default=None, help="写入 Markdown 核验报告")
    ap.add_argument("--max-paragraph", type=int, default=400)
    ap.add_argument("--json", action="store_true", help="同时输出 JSON 统计")
    args = ap.parse_args()

    md_path = Path(args.md).resolve()
    if not md_path.exists():
        raise SystemExit(f"找不到 Markdown：{md_path}")
    md_text = md_path.read_text(encoding="utf-8")
    html_path = Path(args.html).resolve() if args.html else md_path.with_suffix(".html")
    html_text = html_path.read_text(encoding="utf-8") if html_path.exists() else None

    errors, warnings = [], []
    ms = md_stats(md_text)
    check_images(md_text, md_path, errors, warnings)
    check_md_claims(md_text, errors, warnings)
    check_paragraphs(md_text, args.max_paragraph, warnings)

    hs = None
    if html_text is None:
        warnings.append(f"未找到对应 HTML（{html_path.name}），仅完成 Markdown 侧核验")
    else:
        hs = html_stats(html_text)
        compare_stats(ms, hs, errors)
        external = re.findall(
            r'<(?:img|script|iframe|link|source|video|audio)[^>]*\s(?:src|href)="(?!data:)([^"]+)"',
            html_text)
        if external:
            errors.append(f"HTML 含外部资源引用 {len(external)} 处：{external[:3]}")
        leftover = re.findall(r"!\[[^\]]*\]\([^)]+\)", html_text)
        if leftover:
            errors.append(f"HTML 残留未渲染的 Markdown 图片语法 {len(leftover)} 处")

    print("== 实物统计（从文件重新统计）==")
    print(f"Markdown：{md_path}")
    if hs:
        print(f"HTML：{html_path}")
    print("项目\tMarkdown\tHTML")
    labels = [
        ("units", "讲解单元(h2 单元)"), ("h2", "h2"), ("h3", "h3"), ("h4", "h4"),
        ("images_total", "图片总数"), ("svg_images", "内嵌 SVG 图"),
        ("page_images", "原页图(路径 pages/)"), ("figure_images", "重绘图(路径 figs/)"),
        ("tables", "表格"), ("law_blocks", "法条块"), ("key_blocks", "关键判断块"),
        ("quote_blocks", "课件原句块"), ("case_blocks", "案例块"), ("terms", "术语标记"),
    ]
    for key, label in labels:
        mv = ms.get(key, "—")
        hv = hs.get(key, "—") if hs else "—"
        print(f"{label}\t{mv}\t{hv}")
    if hs:
        print(f"目录项/锚点\t—\t{hs['toc_items']}/{hs['anchors']}")

    if errors:
        print(f"\n== 错误 {len(errors)} 项（必须返修）==")
        for e in errors:
            print(" - " + e)
    if warnings:
        print(f"\n== 提示 {len(warnings)} 项（人工确认）==")
        for w in warnings:
            print(" - " + w)
    verdict = "通过" if not errors else "不通过"
    print(f"\n结论：{verdict}（错误 {len(errors)}，提示 {len(warnings)}）")

    if args.out:
        out = Path(args.out)
        lines = [
            "# 交付物核验报告", "",
            f"- Markdown：`{md_path}`",
            f"- HTML：`{html_path}`（{'已核验' if hs else '未找到'}）",
            f"- 结论：**{verdict}**（错误 {len(errors)} / 提示 {len(warnings)}）", "",
            "## 一、实物统计（从文件重新统计）", "",
            "| 项目 | Markdown | HTML |", "| --- | --- | --- |",
        ]
        for key, label in labels:
            mv = ms.get(key, "—")
            hv = hs.get(key, "—") if hs else "—"
            lines.append(f"| {label} | {mv} | {hv} |")
        if hs:
            lines.append(f"| 目录项 / 锚点 | — | {hs['toc_items']} / {hs['anchors']} |")
        lines += ["", "## 二、错误", ""]
        lines += [f"- {e}" for e in errors] or ["- 无"]
        lines += ["", "## 三、提示（人工确认）", ""]
        lines += [f"- {w}" for w in warnings] or ["- 无"]
        out.write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
        print(f"报告已写入：{out}")

    if args.json:
        print(json.dumps({"md": ms, "html": hs, "errors": errors, "warnings": warnings},
                         ensure_ascii=False, indent=2))
    raise SystemExit(1 if errors else 0)


if __name__ == "__main__":
    main()
