# -*- coding: utf-8 -*-
"""文字层抽取与清洗（R5/R9/R10）：PPTX 或 PDF → 每页一份清洗稿 + 合并全文。

用法：
    python extract_text.py <课件.pptx|讲义.pdf> --out <run目录>/01_parsed/text

清洗规则：剔除页脚／日期／页码／署名占位符；按“占位符类型 + 坐标”去重；
识别 Wingdings 等符号字体项目符号（含版式、母版继承），按 lvl 还原为 Markdown 列表层级，
符号字形本身不进正文；列表符号样式不作要求，按层级还原即可。
原始课件只读；输出只进 run 目录。
"""
import argparse
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

sys.stdout.reconfigure(encoding="utf-8")

from probe_pptx import NS, qn, load_xml, rels_of, norm_path, xfrm_of

PRIVATE_RE = re.compile(r"[\uf000-\uf8ff]")
NOISE_TYPES = {"dt", "ftr", "sldNum", "hdr"}
BULLET_TAGS = (qn("a", "buChar"), qn("a", "buAutoNum"))


def clean_run_text(t):
    return PRIVATE_RE.sub("", t or "")


def bullet_levels_from(root):
    """收集一个版式或母版中定义过的项目符号层级与类型（bullet／order）。"""
    levels = {}
    for el in root.iter():
        tag = el.tag.split("}")[-1]
        if not tag.endswith("pPr"):
            continue
        kind = "bullet" if el.find(BULLET_TAGS[0]) is not None else (
            "order" if el.find(BULLET_TAGS[1]) is not None else None)
        if kind is None:
            continue
        lvl = el.get("lvl")
        if lvl is None and tag.startswith("lvl") and tag[3:4].isdigit():
            lvl = str(int(tag[3]) - 1)
        levels[int(lvl or 0)] = kind
    return levels


def inherited_bullets(zf, part):
    """沿 幻灯片 → 版式 → 母版 取继承的项目符号层级（R10：符号多定义在版式上）。"""
    levels = {}
    for target, mode, rtype in rels_of(zf, part).values():
        if mode != "Internal" or not target or "slideLayout" not in rtype:
            continue
        layout_part = norm_path(part, target)
        levels.update(bullet_levels_from(load_xml(zf, layout_part)))
        for t2, m2, r2 in rels_of(zf, layout_part).values():
            if m2 == "Internal" and t2 and "slideMaster" in r2:
                levels.update(bullet_levels_from(load_xml(zf, norm_path(layout_part, t2))))
    return levels


def slide_blocks(root, bullet_lvls=None):
    """返回 [(层级缩进, 文本)]，保留段落顺序与列表层级，剔除噪声占位符。"""
    bullet_lvls = bullet_lvls or {}
    lines = []
    for sp in root.iter(qn("p", "sp")):
        ph = sp.find(".//" + qn("p", "ph"))
        ph_type = ph.get("type", "body") if ph is not None else None
        if ph_type in NOISE_TYPES:
            continue
        box = xfrm_of(sp)
        for p in sp.iter(qn("a", "p")):
            ppr = p.find(qn("a", "pPr"))
            lvl = int(ppr.get("lvl", 0)) if ppr is not None else 0
            kind = None
            if ppr is not None:
                if ppr.find(BULLET_TAGS[0]) is not None:
                    kind = "bullet"
                elif ppr.find(BULLET_TAGS[1]) is not None:
                    kind = "order"
            if kind is None:
                kind = bullet_lvls.get(lvl)
            suppressed = ppr is not None and ppr.find(qn("a", "buNone")) is not None
            if suppressed or ph_type in ("title", "ctrTitle"):
                kind = None
            segments = [""]
            for node in p.iter():
                if node.tag == qn("a", "t"):
                    segments[-1] += node.text or ""
                elif node.tag == qn("a", "br"):
                    segments.append("")
            for k, seg in enumerate(segments):
                text = clean_run_text(seg).strip()
                if not text:
                    continue
                marker = "- " if kind == "bullet" else ("1. " if kind == "order" else "")
                prefix = "  " * lvl + (marker if k == 0 else "")
                lines.append((box, prefix + text))
    return lines


def table_lines(root):
    out = []
    for tbl in root.iter(qn("a", "tbl")):
        out.append((None, "[表格]"))
        for tr in tbl.findall(qn("a", "tr")):
            cells = []
            for tc in tr.findall(qn("a", "tc")):
                txt = clean_run_text("".join(n.text or "" for n in tc.iter(qn("a", "t")))).strip()
                cells.append(txt)
            out.append((None, "| " + " | ".join(cells) + " |"))
        fills = sum(1 for tcpr in tbl.iter(qn("a", "tcPr"))
                    if tcpr.find(qn("a", "solidFill")) is not None)
        if fills >= 10:
            out.append((None, f"[注意] 本表含 {fills} 处单元格底色，语义可能靠颜色表达，须渲染页图视觉读取（R7）。"))
    return out


def extract_pptx(src, out):
    zf = zipfile.ZipFile(src)
    pres = load_xml(zf, "ppt/presentation.xml")
    pres_rels = rels_of(zf, "ppt/presentation.xml")
    parts = []
    for sld in pres.iter(qn("p", "sldId")):
        rid = sld.get(qn("r", "id"))
        if rid in pres_rels:
            parts.append(norm_path("ppt/presentation.xml", pres_rels[rid][0]))
    merged = []
    for idx, part in enumerate(parts, start=1):
        root = load_xml(zf, part)
        lines = slide_blocks(root, inherited_bullets(zf, part)) + table_lines(root)
        seen = set()
        body = []
        for box, text in lines:
            key = (str(box), text)
            if key in seen:
                continue
            seen.add(key)
            body.append(text)
        hidden = root.get("show") == "0"
        head = f"<!-- 源：{src.name} 第 {idx} 页{'（隐藏页，R8）' if hidden else ''} -->"
        content = head + "\n\n" + ("\n".join(body) if body else "[空白页或仅含噪声占位符，R9 登记省略]")
        (out / f"p{idx:03d}.md").write_text(content + "\n", encoding="utf-8")
        merged.append(f"===== 第 {idx} 页{'（隐藏页）' if hidden else ''} =====\n" +
                      ("\n".join(body) if body else "[空白页]"))
    (out.parent / "全文.txt").write_text("\n\n".join(merged) + "\n", encoding="utf-8")
    zf.close()
    return len(parts)


def extract_pdf(src, out):
    try:
        import fitz  # PyMuPDF，仅 PDF 输入时需要
    except ImportError:
        raise SystemExit(
            "抽取 PDF 需要 PyMuPDF，当前环境未安装。\n"
            "  安装：pip install pymupdf\n"
            "  或改用 PPTX 输入（extract_text.py 只支持 PPTX 时无需该依赖）。")
    bullet_glyphs = re.compile(r"^[ \t]*[Ø¡§•·]\s*", re.M)
    doc = fitz.open(src)
    merged = []
    for idx, page in enumerate(doc, start=1):
        text = bullet_glyphs.sub("", page.get_text("text")).strip()
        note = "" if len(text) >= 20 else "\n\n[文字层极薄，疑扫描件或图片页，走 OCR 降级链，见 references/03]"
        (out / f"p{idx:03d}.md").write_text(
            f"<!-- 源：{src.name} 第 {idx} 页 -->\n\n{text}{note}\n", encoding="utf-8")
        merged.append(f"===== 第 {idx} 页 =====\n{text}{note}")
    (out.parent / "全文.txt").write_text("\n\n".join(merged) + "\n", encoding="utf-8")
    return len(doc)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    src, out = Path(args.src), Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    n = extract_pdf(src, out) if src.suffix.lower() == ".pdf" else extract_pptx(src, out)
    print(f"已抽取 {n} 页到 {out}，合并全文见 {out.parent/'全文.txt'}。")


if __name__ == "__main__":
    main()
