# -*- coding: utf-8 -*-
"""PPTX 结构探查：输出 probe.json 与 结构清单.md（对应 references/02 的 22 个探查项）。

用法：
    python probe_pptx.py <课件.pptx> --out <run目录>/01_parsed [--name 课件简称]

只读解析 OOXML（zipfile + xml.etree），不修改原始课件，不依赖第三方库。
"""
import argparse
import collections
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

sys.stdout.reconfigure(encoding="utf-8")

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
for k, v in NS.items():
    ET.register_namespace(k, v)

ANIM_TAGS = {f"{{{NS['p']}}}{t}" for t in
             ("anim", "animMotion", "animEffect", "animRot", "animScale", "animClr", "set", "cmd")}
PLACEHOLDER_NOISE = {"dt", "ftr", "sldNum", "hdr"}
SCOPE_RE = re.compile(r"主要讲授|不讲|略讲|重点|(?<!不)了解|不要求|课后阅读|自学")
CHAPTER_RE = re.compile(r"^\s*([一二三四五六七八九十]+\s*[、．.]|0\s|\d+\s*[.、])")
DUP_CHAR_RE = re.compile(r"([一-鿿])\1([一-鿿])\2")


def qn(prefix, tag):
    return f"{{{NS[prefix]}}}{tag}"


def load_xml(zf, name):
    return ET.fromstring(zf.read(name))


def rels_of(zf, part):
    """返回 part 对应 rels 的 {rId: (target, target_mode, type)}。"""
    p = Path(part)
    rel_name = str(p.parent / "_rels" / (p.name + ".rels")).replace("\\", "/")
    out = {}
    if rel_name in zf.namelist():
        for rel in load_xml(zf, rel_name):
            out[rel.get("Id")] = (rel.get("Target"), rel.get("TargetMode", "Internal"), rel.get("Type", ""))
    return out


def norm_path(base_part, target):
    parts = Path(base_part).parent.parts
    for seg in target.replace("\\", "/").split("/"):
        if seg == "..":
            parts = parts[:-1]
        elif seg not in (".", ""):
            parts = parts + (seg,)
    return "/".join(parts)


def shape_text(shape):
    paras = []
    for p in shape.iter(qn("a", "p")):
        t = "".join(n.text or "" for n in p.iter(qn("a", "t")))
        if t.strip():
            paras.append(t)
    return paras


def xfrm_of(shape):
    xfrm = shape.find(".//" + qn("a", "xfrm"))
    if xfrm is None:
        return None
    off, ext = xfrm.find(qn("a", "off")), xfrm.find(qn("a", "ext"))
    if off is None or ext is None:
        return None
    try:
        return (int(off.get("x", 0)), int(off.get("y", 0)),
                int(ext.get("cx", 0)), int(ext.get("cy", 0)))
    except ValueError:
        return None


DATE_RE = re.compile(r"^\s*\d{1,4}\s*[./\-年]\s*\d{1,2}(\s*[./\-月]\s*\d{1,2}\s*日?)?\s*$")
PAGENUM_RE = re.compile(r"^\s*\d{1,4}\s*$")


def footer_like(text, box, cy):
    """判断一段文字是否属于页脚型噪声（日期、页码、底边短署名），只用于重叠检测的过滤。"""
    t = (text or "").strip()
    if not t:
        return True
    if DATE_RE.match(t) or PAGENUM_RE.match(t):
        return True
    if cy and box:
        bottom = box[1] + box[3]
        return len(t) <= 12 and bottom >= 0.85 * cy
    return False


def container_child(b1, b2):
    """一个框几乎完全包住另一个、且面积相差很大时，视为“容器框套子标注”，不算重叠。"""
    a1, a2 = b1[2] * b1[3], b2[2] * b2[3]
    if not a1 or not a2:
        return False
    small, large = min(a1, a2), max(a1, a2)
    if large / small < 6:
        return False
    x1, y1, w1, h1 = b1
    x2, y2, w2, h2 = b2
    iw = min(x1 + w1, x2 + w2) - max(x1, x2)
    ih = min(y1 + h1, y2 + h2) - max(y1, y2)
    return iw > 0 and ih > 0 and (iw * ih) / small > 0.9


def intersects(b1, b2):
    x1, y1, w1, h1 = b1
    x2, y2, w2, h2 = b2
    iw = min(x1 + w1, x2 + w2) - max(x1, x2)
    ih = min(y1 + h1, y2 + h2) - max(y1, y2)
    if iw <= 0 or ih <= 0:
        return False
    small = min(w1 * h1, w2 * h2)
    return small > 0 and (iw * ih) / small > 0.5


def probe(path):
    zf = zipfile.ZipFile(path)
    names = zf.namelist()
    pres = load_xml(zf, "ppt/presentation.xml")
    pres_rels = rels_of(zf, "ppt/presentation.xml")

    size = pres.find(qn("p", "sldSz"))
    cx, cy = (int(size.get("cx")), int(size.get("cy"))) if size is not None else (0, 0)

    # 页序以 sldIdLst 为准
    slide_parts = []
    for sld in pres.iter(qn("p", "sldId")):
        rid = sld.get(qn("r", "id"))
        if rid in pres_rels:
            slide_parts.append(norm_path("ppt/presentation.xml", pres_rels[rid][0]))

    result = {
        "file": str(path),
        "slide_size": [cx, cy],
        "aspect": round(cx / cy, 3) if cy else None,
        "slide_count": len(slide_parts),
        "order_source": "ppt/presentation.xml sldIdLst",
        "hidden_slides": [], "blank_slides": [], "placeholder_dups": [],
        "footers": {}, "anim_slides": [], "table_slides": [], "pic_slides": [],
        "vertical_text_slides": [], "shape_text_slides": [], "overlap_suspects": [],
        "notes_slides": [], "external_links": [],
        "fonts": [], "embedded_fonts": pres.find(qn("p", "embeddedFontLst")) is not None,
        "bullet_fonts": {}, "media": [], "chapters": [], "scope_directives": [],
        "iso_groups": [], "other_objects": {}, "text_layer": [],
        "uncheckable": [],
    }
    fonts, bullets = set(), collections.defaultdict(lambda: collections.defaultdict(int))
    signatures = collections.defaultdict(list)

    for idx, part in enumerate(slide_parts, start=1):
        root = load_xml(zf, part)
        rels = rels_of(zf, part)
        page = {"index": idx, "part": part}
        if root.get("show") == "0":
            result["hidden_slides"].append(idx)

        shapes = list(root.iter(qn("p", "sp")))
        texts, boxes = [], []
        placeholders = collections.defaultdict(list)
        for sp in shapes:
            paras = shape_text(sp)
            ph = sp.find(".//" + qn("p", "ph"))
            ph_type = ph.get("type", "body") if ph is not None else None
            if ph_type:
                placeholders[ph_type].append({"box": xfrm_of(sp), "text": " / ".join(paras)[:80]})
            if paras and ph_type not in PLACEHOLDER_NOISE:
                texts.extend(paras)
            if paras and ph_type not in PLACEHOLDER_NOISE:
                t = "".join(paras)
                box = xfrm_of(sp)
                if box and not footer_like(t, box, cy):
                    boxes.append((box, t))
        for latin in root.iter(qn("a", "latin")):
            if latin.get("typeface"):
                fonts.add(latin.get("typeface"))
        for ppr in root.iter(qn("a", "pPr")):
            lvl = int(ppr.get("lvl", 0))
            bu = ppr.find(qn("a", "buChar"))
            bf = ppr.find(qn("a", "buFont"))
            if bu is not None:
                bullets[bu.get("char")][f"lvl={lvl};font={bf.get('typeface') if bf is not None else '?'}"] += 1

        body_text = "\n".join(texts)
        # 空白页：除页脚/日期/页码占位符外无正文
        if not body_text.strip():
            result["blank_slides"].append(idx)
        for t, items in placeholders.items():
            if t in PLACEHOLDER_NOISE:
                result["footers"].setdefault(t, set()).update(
                    i["text"] for i in items if i["text"])
            if len(items) > 1:
                coords = collections.Counter(str(i["box"]) for i in items)
                result["placeholder_dups"].append(
                    {"slide": idx, "type": t, "count": len(items),
                     "boxes": [i["box"] for i in items],
                     "anomalous_origin": any(i["box"] and i["box"][0] == 0 and i["box"][1] > 0 for i in items),
                     "distinct_boxes": len(coords)})

        timing = root.find(qn("p", "timing"))
        if timing is not None:
            n = sum(1 for e in timing.iter() if e.tag in ANIM_TAGS)
            result["anim_slides"].append({"slide": idx, "anim_nodes": n,
                                          "par_nodes": sum(1 for _ in timing.iter(qn("p", "par")))})

        for gf in root.iter(qn("p", "graphicFrame")):
            for tbl in gf.iter(qn("a", "tbl")):
                rows = tbl.findall(qn("a", "tr"))
                cells = list(tbl.iter(qn("a", "tc")))
                fills = sum(1 for tcpr in tbl.iter(qn("a", "tcPr"))
                            if tcpr.find(qn("a", "solidFill")) is not None)
                tbl_text = sum(len(t) for t in
                               (n.text or "" for n in tbl.iter(qn("a", "t"))))
                result["table_slides"].append({
                    "slide": idx, "rows": len(rows), "cells": len(cells),
                    "solidFill": fills, "text_chars": tbl_text,
                    "color_semantic_suspect": fills >= 8})

        pics = []
        for pic in root.iter(qn("p", "pic")):
            blip = pic.find(".//" + qn("a", "blip"))
            rid = blip.get(qn("r", "embed")) if blip is not None else None
            target = rels.get(rid, (None,))[0] if rid else None
            box = xfrm_of(pic)
            area = (box[2] * box[3] / (cx * cy)) if box and cx * cy else 0
            pics.append({"media": norm_path(part, target) if target else None,
                         "area_ratio": round(area, 3)})
        if pics:
            result["pic_slides"].append({"slide": idx, "pics": pics,
                                         "max_area_ratio": max(p["area_ratio"] for p in pics)})

        vert = sorted({bp.get("vert") for bp in root.iter(qn("a", "bodyPr"))
                       if bp.get("vert")})
        if vert:
            result["vertical_text_slides"].append({"slide": idx, "vert": vert})

        shape_only = [sp for sp in shapes
                      if sp.find(".//" + qn("p", "ph")) is None and shape_text(sp)]
        if shape_only:
            result["shape_text_slides"].append(
                {"slide": idx, "count": len(shape_only),
                 "samples": [" / ".join(shape_text(sp))[:60] for sp in shape_only[:5]]})

        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                (b1, t1), (b2, t2) = boxes[i], boxes[j]
                if intersects(b1, b2) and t1 and t2 and not container_child(b1, b2):
                    result["overlap_suspects"].append(
                        {"slide": idx, "texts": [t1[:40], t2[:40]]})
        dup = (DUP_CHAR_RE.search(body_text)
               or DUP_CHAR_RE.search("".join(n.text or "" for n in root.iter(qn("a", "t")))))
        if dup:
            result["overlap_suspects"].append(
                {"slide": idx, "texts": ["抽取文本出现连续叠字：" + dup.group(0)]})

        for rid, (target, mode, rtype) in rels.items():
            if mode == "External":
                result["external_links"].append({"slide": idx, "target": target})
            if rtype.endswith("/notesSlide"):
                ntext = ""
                npart = norm_path(part, target)
                if npart in names:
                    nroot = load_xml(zf, npart)
                    for sp in nroot.iter(qn("p", "sp")):
                        ph = sp.find(".//" + qn("p", "ph"))
                        if ph is not None and ph.get("type") == "body":
                            ntext = "\n".join(shape_text(sp))
                result["notes_slides"].append({"slide": idx, "chars": len(ntext.strip()),
                                               "has_body": bool(ntext.strip())})

        title = ""
        for sp in shapes:
            ph = sp.find(".//" + qn("p", "ph"))
            if ph is not None and ph.get("type") in ("title", "ctrTitle"):
                title = " / ".join(shape_text(sp))
                break
        if title and CHAPTER_RE.match(title):
            result["chapters"].append({"slide": idx, "title": title[:80]})
        for line in body_text.splitlines():
            if SCOPE_RE.search(line):
                result["scope_directives"].append({"slide": idx, "text": line.strip()[:120]})

        nchar = len(re.sub(r"\s", "", body_text))
        result["text_layer"].append({
            "slide": idx, "chars": nchar,
            "possible_scan": nchar < 20 and any(p["max_area_ratio"] > 0.8
                                                for p in result["pic_slides"] if p["slide"] == idx)})
        tbl_sig = tuple((t["rows"], t["cells"]) for t in result["table_slides"] if t["slide"] == idx)
        title_pattern = re.sub(r"[A-Za-z0-9]+", "#", title).strip()
        # 同构判定：有表格的页按表格结构归组（图示页的装饰形状与图片数量随页变化，不进入签名）；
        # 无表格页须标题模式可归一化且形状数一致，避免把普通文字页误判为一组
        if tbl_sig:
            signatures[("table", tbl_sig)].append(idx)
        elif title_pattern:
            signatures[("text", len(shapes), title_pattern)].append(idx)

    # 项目符号可能继承自版式／母版：一并纳入字符→层级映射（R10）
    for n in names:
        if re.match(r"ppt/(slideLayouts|slideMasters)/[^/]+\.xml$", n):
            try:
                mroot = load_xml(zf, n)
            except Exception:
                result["uncheckable"].append(f"{n} 解析失败，继承项目符号未能核查")
                continue
            for ppr in mroot.iter(qn("a", "pPr")):
                bu = ppr.find(qn("a", "buChar"))
                bf = ppr.find(qn("a", "buFont"))
                if bu is not None:
                    lvl = int(ppr.get("lvl", 0))
                    bullets[bu.get("char")][
                        f"lvl={lvl};font={bf.get('typeface') if bf is not None else '?'};source={n}"] += 1

    result["fonts"] = sorted(fonts)
    result["bullet_fonts"] = {c: dict(v) for c, v in bullets.items()}
    result["footers"] = {k: sorted(v) for k, v in result["footers"].items()}
    result["iso_groups"] = [{"signature": list(map(str, k)), "slides": v, "count": len(v)}
                            for k, v in signatures.items() if len(v) >= 3]
    result["other_objects"] = {
        "smartart": sum(1 for n in names if n.startswith("ppt/diagrams/") and n.endswith("data1.xml")),
        "charts": sum(1 for n in names if n.startswith("ppt/charts/") and n.endswith(".xml")),
        "ole": sum(1 for n in names if n.startswith("ppt/embeddings/")),
        "ink": sum(1 for n in names if "ink" in n.lower() and n.endswith(".xml")),
        "comments": sum(1 for n in names if n.startswith("ppt/comments/")),
        "macros": any(n.endswith("vbaProject.bin") for n in names),
        "embedded_font_parts": sum(1 for n in names if n.startswith("ppt/fonts/")),
        "notes_parts": sum(1 for n in names if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n)),
    }
    for m in names:
        if m.startswith("ppt/media/"):
            data = zf.read(m)
            entry = {"name": m, "kind": m.rsplit(".", 1)[-1].lower(), "bytes": len(data),
                     "vector": m.lower().endswith((".wmf", ".emf"))}
            if m.lower().endswith((".png", ".jpg", ".jpeg", ".gif", ".bmp")):
                try:
                    from PIL import Image
                    import io
                    with Image.open(io.BytesIO(data)) as im:
                        entry["w"], entry["h"] = im.size
                except Exception:
                    entry["w"] = entry["h"] = None
            result["media"].append(entry)
    zf.close()
    return result


CHECK_ITEMS = [
    ("文件与页面尺寸", lambda r: f"{r['slide_size']}，宽高比 {r['aspect']}"),
    ("页数与页序", lambda r: f"{r['slide_count']} 页，页序来源 {r['order_source']}"),
    ("隐藏页", lambda r: str(r["hidden_slides"]) or "无"),
    ("空白页", lambda r: str(r["blank_slides"]) or "无"),
    ("重复占位符", lambda r: f"{len(r['placeholder_dups'])} 处"),
    ("页脚／署名／日期／页码", lambda r: json.dumps(r["footers"], ensure_ascii=False)[:300]),
    ("动画页", lambda r: str([a["slide"] for a in r["anim_slides"]]) or "无"),
    ("表格页", lambda r: f"{len(r['table_slides'])} 个表格；疑靠底色表达语义："
                       + str([t["slide"] for t in r["table_slides"] if t["color_semantic_suspect"]])),
    ("图片页", lambda r: str([p["slide"] for p in r["pic_slides"]]) or "无"),
    ("矢量图 WMF／EMF", lambda r: str([m["name"] for m in r["media"] if m["vector"]]) or "无"),
    ("竖排文本", lambda r: str([v["slide"] for v in r["vertical_text_slides"]]) or "无"),
    ("形状内文字", lambda r: f"{len(r['shape_text_slides'])} 页含非占位符形状文字"),
    ("疑似文本重叠", lambda r: str(sorted({o["slide"] for o in r["overlap_suspects"]})) or "无"),
    ("备注页", lambda r: f"备注部件 {r['other_objects'].get('notes_parts', 0)} 个，挂接到页面 {len(r['notes_slides'])} 个，其中有正文："
                       + str([n["slide"] for n in r["notes_slides"] if n["has_body"]])),
    ("外部链接", lambda r: f"{len(r['external_links'])} 条"),
    ("字体与嵌入情况", lambda r: f"嵌入字体：{r['embedded_fonts']}；字体：{'、'.join(r['fonts'])}"),
    ("符号字体项目符号", lambda r: json.dumps(r["bullet_fonts"], ensure_ascii=False)[:400] or "无"),
    ("课件章节编号", lambda r: f"{len(r['chapters'])} 页带章节前缀标题"),
    ("范围指令", lambda r: f"{len(r['scope_directives'])} 处"),
    ("同构页分组", lambda r: str([g["slides"] for g in r["iso_groups"]]) or "未检出（需人工复核标题与表格结构）"),
    ("其他对象", lambda r: json.dumps(r["other_objects"], ensure_ascii=False)),
    ("文字层完整性", lambda r: "疑扫描页：" + str([t["slide"] for t in r["text_layer"] if t["possible_scan"]]) or "无"),
]


def write_summary(r, out_md, name):
    lines = [f"# 结构清单：{name}", "",
             f"- 源文件：`{r['file']}`",
             f"- 页数：{r['slide_count']}（页序以 sldIdLst 为准）",
             f"- 页面尺寸：{r['slide_size']} EMU，宽高比 {r['aspect']}",
             "", "## 探查项结论", "",
             "| # | 探查项 | 结论 |", "| --- | --- | --- |"]
    for i, (label, fn) in enumerate(CHECK_ITEMS, start=1):
        try:
            val = str(fn(r))
        except Exception as exc:  # 探查项失败必须显式标注，不留空
            val = f"未能核查：{exc}"
        lines.append(f"| {i} | {label} | {val.replace('|', '｜')} |")
    lines += ["", "## 需视觉读取的页（底色／箭头／图形内文字承载语义）", ""]
    pages = sorted({t["slide"] for t in r["table_slides"] if t["color_semantic_suspect"]}
                   | {v["slide"] for v in r["vertical_text_slides"]}
                   | {o["slide"] for o in r["overlap_suspects"]})
    lines.append("、".join(map(str, pages)) if pages else "未自动检出；仍须抽查页图核对。")
    lines += ["", "## 需 OCR 的页", ""]
    scans = [t["slide"] for t in r["text_layer"] if t["possible_scan"]]
    lines.append("、".join(map(str, scans)) if scans else "未检出疑扫描页。")
    lines += ["", "## 隐藏页处理决定", ""]
    if r["hidden_slides"]:
        for s in r["hidden_slides"]:
            lines.append(f"- 第 {s} 页：默认纳入讲解，标注“讲解师补充、非课件讲授内容”，并登记页码映射表（R8）。")
    else:
        lines.append("无隐藏页。")
    lines += ["", "## 范围指令（R12，须遵循）", ""]
    for d in r["scope_directives"]:
        lines.append(f"- 第 {d['slide']} 页：{d['text']}")
    if not r["scope_directives"]:
        lines.append("未检出。")
    lines += ["", "## 同构页组（R6，默认归并）", ""]
    for i, g in enumerate(r["iso_groups"], start=1):
        lines.append(f"- G{i}：{g['slides']}（结构签名 {g['signature']}；归并为对照表 + 差异说明，需人工确认标题模式）")
    if not r["iso_groups"]:
        lines.append("未自动检出；同构判定需结合标题模式人工复核。")
    lines += ["", "## 存疑页", ""]
    for o in r["overlap_suspects"][:20]:
        lines.append(f"- 第 {o['slide']} 页：{' / '.join(o['texts'])}（待与页图比对）")
    if not r["overlap_suspects"]:
        lines.append("无。")
    lines += ["", "## 未能核查项", ""]
    lines += (["- " + x for x in r["uncheckable"]] if r["uncheckable"]
              else ["无自动探查失败项。动画中间帧、图形语义与章节归并结论仍须人工结合页图复核。"])
    out_md.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--out", required=True)
    ap.add_argument("--name", default=None)
    args = ap.parse_args()
    src = Path(args.pptx)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    name = args.name or src.stem
    r = probe(src)
    (out / "probe.json").write_text(json.dumps(r, ensure_ascii=False, indent=1), encoding="utf-8")
    write_summary(r, out / "结构清单.md", name)
    print(f"已输出 {out/'probe.json'} 与 {out/'结构清单.md'}；页数 {r['slide_count']}，"
          f"隐藏页 {r['hidden_slides']}，空白页 {r['blank_slides']}，动画页 {len(r['anim_slides'])}，"
          f"表格页 {len(r['table_slides'])}。")


if __name__ == "__main__":
    main()
