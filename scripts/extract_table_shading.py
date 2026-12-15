#!/usr/bin/env python3
"""抽取表格单元格底色与文字，输出可直接核对的矩阵（配合 R7：图形语义视觉读取）。

为什么需要：法学课件常把"谁负责、谁承担费用/风险"编码在单元格底色里，文字层几乎为空。
本脚本把 pptx 中 a:tbl 的行列、合并跨度、底色 RGB 与文字导出为矩阵，供逐页目视复核。
不做语义推断——底色含义由讲解时结合页图判定。

用法：
    python extract_table_shading.py <课件.pptx> --pages 137-152 --out <run>/01_parsed/表格底色重建.md

只读 pptx，不修改原件；输出只写指定路径。
只依赖 Python 标准库（zipfile + xml.etree），不需要安装第三方包。
"""

import argparse
import json
import os
import sys
import zipfile
from xml.etree import ElementTree as etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def parse_pages(spec, total):
    if not spec:
        return list(range(1, total + 1))
    pages = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            pages.update(range(int(a), int(b) + 1))
        else:
            pages.add(int(part))
    return sorted(p for p in pages if 1 <= p <= total)


def slide_paths(zf):
    """按 presentation.xml 的 sldIdLst 顺序返回 slide xml 路径。"""
    pres = etree.fromstring(zf.read("ppt/presentation.xml"))
    rels = etree.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
    rid_to_target = {
        rel.get("Id"): rel.get("Target") for rel in rels.findall("rel:Relationship", NS)
    }
    paths = []
    for sld in pres.findall(".//p:sldIdLst/p:sldId", NS):
        rid = sld.get("{%s}id" % NS["r"])
        target = rid_to_target[rid].replace("../", "")
        paths.append("ppt/" + target if not target.startswith("ppt/") else target)
    return paths


def cell_color(tc):
    """返回单元格纯色填充（srgbClr）的十六进制值，无则 None。"""
    tcpr = tc.find("a:tcPr", NS)
    if tcpr is None:
        return None
    for tag in ("a:solidFill",):
        fill = tcpr.find(tag, NS)
        if fill is not None:
            srgb = fill.find("a:srgbClr", NS)
            if srgb is not None:
                return srgb.get("val")
            scheme = fill.find("a:schemeClr", NS)
            if scheme is not None:
                return "scheme:" + scheme.get("val")
    return None


def cell_text(tc):
    parts = [t.text or "" for t in tc.findall(".//a:t", NS)]
    return "".join(parts).strip()


def table_matrix(tbl):
    rows = []
    for tr in tbl.findall("a:tr", NS):
        row = []
        for tc in tr.findall("a:tc", NS):
            grid_span = tc.get("gridSpan")
            h_merge = tc.get("hMerge")
            row.append(
                {
                    "text": cell_text(tc),
                    "color": cell_color(tc),
                    "gridSpan": int(grid_span) if grid_span else 1,
                    "hMerge": h_merge == "1",
                    "vMerge": tc.get("vMerge") == "1",
                }
            )
        rows.append(row)
    return rows


def render_markdown(paths, pages, out_md, src_name):
    lines = [
        "# 表格底色与文字矩阵（脚本抽取，供目视复核）",
        "",
        f"- 源文件：`{src_name}`",
        f"- 抽取页码：{pages[0]}–{pages[-1]}" if pages == list(range(pages[0], pages[-1] + 1)) else f"- 抽取页码：{pages}",
        "- 方法：按 `presentation.xml` 的 `sldIdLst` 取页序，读取 `a:tbl` 的 `a:tr`／`a:tc`，"
        "导出文字、`srgbClr` 底色与合并跨度。**不做语义推断**，底色含义须结合页图判定（R7）。",
        "- 图例：`·` = 无底色；`#RRGGBB` = 该单元格纯色填充；`(span=N)` = 横向合并 N 列；`(v)` = 纵向被合并。",
        "",
    ]
    for page in pages:
        tree = etree.fromstring(zf_read(paths[page - 1]))
        tables = tree.findall(".//a:tbl", NS)
        lines.append(f"## 第 {page} 页" + ("（本页无表格）" if not tables else ""))
        if not tables:
            texts = [t.text for t in tree.findall(".//a:t", NS) if t.text and t.text.strip()]
            if texts:
                lines.append("")
                lines.append("页面文字：" + " ／ ".join(texts[:12]))
            lines.append("")
            continue
        for ti, tbl in enumerate(tables, 1):
            rows = table_matrix(tbl)
            colors = sorted({c["color"] for r in rows for c in r if c["color"]})
            lines.append("")
            lines.append(f"表 {ti}：{len(rows)} 行 × {max(len(r) for r in rows)} 列；底色 {', '.join(colors) if colors else '无'}")
            lines.append("")
            for ri, row in enumerate(rows, 1):
                cells = []
                for c in row:
                    mark = "·" if not c["color"] else "#" + c["color"].replace("scheme:", "S:")
                    if c["hMerge"]:
                        mark += "(v)"
                    if c["gridSpan"] > 1:
                        mark += f"(span={c['gridSpan']})"
                    txt = c["text"].replace("\n", " ")
                    cells.append(f"{mark} {txt}".strip())
                lines.append(f"R{ri}: " + " | ".join(cells))
                lines.append("")
        lines.append("")
    with open(out_md, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(lines))


zf = None


def zf_read(path):
    return zf.read(path)


def main():
    global zf
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--pages", default="")
    ap.add_argument("--out", required=True)
    ap.add_argument("--json", default="")
    args = ap.parse_args()

    with zipfile.ZipFile(args.pptx) as z:
        zf = z
        paths = slide_paths(z)
        total = len(paths)
        pages = parse_pages(args.pages, total)
        out_dir = os.path.dirname(os.path.abspath(args.out))
        if out_dir and not os.path.isdir(out_dir):
            os.makedirs(out_dir)
        render_markdown(paths, pages, args.out, os.path.basename(args.pptx))
        if args.json:
            data = {}
            for page in pages:
                tree = etree.fromstring(z.read(paths[page - 1]))
                data[page] = [table_matrix(t) for t in tree.findall(".//a:tbl", NS)]
            with open(args.json, "w", encoding="utf-8", newline="\n") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
        print(f"已输出 {args.out}（{len(pages)} 页，源共 {total} 页）")


if __name__ == "__main__":
    sys.exit(main())
