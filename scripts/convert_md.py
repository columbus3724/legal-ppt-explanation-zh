# -*- coding: utf-8 -*-
r"""讲义 Markdown → 自包含 HTML（默认）／XeLaTeX 源（按需 PDF）。

用法：
    python convert_md.py <讲义.md> --out <讲义.html> [--title 标题]
    python convert_md.py <讲义.md> --out <讲义.tex> --format tex [--pdf]

HTML：内嵌 CSS、系统字体、不引用外部资源；图片以 base64 内嵌，断网可读；
      暖纸色衬线版式（templates/讲义样式.html）；自动生成可点击目录（h2/h3 锚点）与
      右下角“回到顶部”；支持 h4 分类标题、按缩进嵌套的有序/无序列表、图片卡片与图注；
      裸 URL 与 [文字](url) 一律渲染为可点击超链接。
TeX：使用 templates/讲义模板.tex；--pdf 时调用 xelatex 实际编译，失败即报错，不声称已生成；
      生成可点击目录页与 PDF 书签（\pdfbookmark），URL 渲染为 \url。
块标记：> [!QUOTE] 原句块｜> [!LAW] 法条块｜> [!KEY] 关键判断｜> [!CASE] 案例块；无标记 > 视为原句块。
"""
import argparse
import base64
import html
import mimetypes
import re
import subprocess
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

MARKERS = {"QUOTE": "quote", "LAW": "law", "KEY": "key", "CASE": "case"}

# 裸 URL 与 Markdown 链接 [文字](url)。URL 结束于空白或中文标点，避免把后续正文吞进链接。
URL_RE = re.compile(r"https?://[^\s<>()\[\]｜|，。；、）」》]+")
LINK_RE = re.compile(r"\[([^\]\n]+)\]\((https?://[^)\s]+)\)|(https?://[^\s<>()\[\]｜|，。；、）」》]+)")
TERM_RE = re.compile(r"==([^=\n]+)==")


def linkify_html(text):
    """把 [文字](url) 与裸 URL 渲染为可点击链接（target=_blank，不引入外部资源）。"""
    def repl(m):
        label, href, bare = m.group(1), m.group(2), m.group(3)
        if label:
            return '<a href="%s" target="_blank" rel="noopener noreferrer">%s</a>' % (href, label)
        url = bare.rstrip("。，；、)）")
        return '<a href="%s" target="_blank" rel="noopener noreferrer">%s</a>' % (url, url)
    return LINK_RE.sub(repl, text)


def md_link_to_tex(text):
    r"""[文字](url) → 文字（\url{url}），URL 交给 inline_tex 的占位保护。"""
    return re.sub(r"\[([^\]\n]+)\]\((https?://[^)\s]+)\)", r"\1（\2）", text)


def heading_ids(blocks):
    """按文档顺序为 h2/h3 分配锚点 id，返回 {块下标: id} 与 [(层级, 标题, id)]。"""
    ids, items, n = {}, [], 0
    for i, (kind, payload) in enumerate(blocks):
        if kind in ("h2", "h3"):
            n += 1
            ids[i] = "sec-%d" % n
            items.append((int(kind[1]), payload, ids[i]))
    return ids, items


# ---------- 块级解析 ----------

def parse(md):
    lines = md.splitlines()
    blocks, i = [], 0
    while i < len(lines):
        line = lines[i]
        if not line.strip():
            i += 1
            continue
        if line.lstrip().startswith("<!--"):
            while i < len(lines) and "-->" not in lines[i]:
                i += 1
            i += 1
            continue
        if line.strip().startswith("```"):
            lang = line.strip()[3:]
            i += 1
            buf = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                buf.append(lines[i])
                i += 1
            i += 1
            blocks.append(("code", (lang, buf)))
            continue
        m = re.match(r"^(#{1,4})\s+(.*)$", line)
        if m:
            blocks.append(("h" + str(len(m.group(1))), m.group(2).strip()))
            i += 1
            continue
        if re.match(r"^\s*(---|\*\*\*)\s*$", line):
            blocks.append(("hr", None))
            i += 1
            continue
        if line.lstrip().startswith(">"):
            buf = []
            while i < len(lines) and lines[i].lstrip().startswith(">"):
                buf.append(re.sub(r"^\s*> ?", "", lines[i]))
                i += 1
            kind = "quote"
            if buf and re.match(r"^\[!(QUOTE|LAW|KEY|CASE)\]\s*$", buf[0].strip()):
                kind = MARKERS[buf[0].strip()[2:-1]]
                buf = buf[1:]
            blocks.append(("bq", (kind, buf)))
            continue
        if line.strip().startswith("|"):
            buf = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                buf.append(lines[i].strip())
                i += 1
            blocks.append(("table", buf))
            continue
        if re.match(r"^\s*([-*+]|\d+[.、])\s+", line):
            ordered = bool(re.match(r"^\s*\d+[.、]\s+", line))
            buf = []
            while i < len(lines) and (re.match(r"^\s*([-*+]|\d+[.、])\s+", lines[i])
                                      or (lines[i].startswith((" ", "\t")) and lines[i].strip())):
                buf.append(lines[i])
                i += 1
            blocks.append(("ol" if ordered else "ul", buf))
            continue
        buf = [line]
        i += 1
        while i < len(lines) and lines[i].strip() and not re.match(
                r"^(#{1,4}\s|\s*>|\s*\||\s*([-*+]|\d+[.、])\s|\s*```|\s*<!--|\s*---\s*$)", lines[i]):
            buf.append(lines[i])
            i += 1
        blocks.append(("p", buf))
    return blocks


# ---------- 行内渲染 ----------

def inline_html(text):
    text = html.escape(text, quote=False)
    text = re.sub(r"`([^`]+)`", r"<code>\1</code>", text)
    text = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", text)
    text = TERM_RE.sub(r'<mark class="term">\1</mark>', text)
    return linkify_html(text)


def inline_tex(text):
    text = md_link_to_tex(text)
    urls = []

    def keep(m):
        urls.append(m.group(0))
        return "\x00URL%d\x00" % (len(urls) - 1)

    text = URL_RE.sub(keep, text)
    text = TERM_RE.sub(lambda m: "\x00T\x00" + m.group(1) + "\x00/T\x00", text)
    repl = {"\\": r"\textbackslash{}", "&": r"\&", "%": r"\%", "$": r"\$",
            "#": r"\#", "_": r"\_", "{": r"\{", "}": r"\}", "~": r"\textasciitilde{}",
            "^": r"\textasciicircum{}"}
    text = "".join(repl.get(c, c) for c in text)
    text = re.sub(r"\\textbf\{([^{}]*)\}", r"\1", text)  # 防重复
    text = re.sub(r"\*\*([^*]+)\*\*", r"\\textbf{\1}", text)
    text = text.replace("\x00T\x00", r"\textcolor{titlefg}{\textbf{").replace("\x00/T\x00", "}}")
    for i, u in enumerate(urls):
        text = text.replace("\x00URL%d\x00" % i, r"\url{%s}" % u)
    return text


def join_lines(lines):
    return "".join(l.strip() for l in lines if l.strip())


def table_rows(buf):
    rows = []
    for line in buf:
        cells = [c.strip() for c in line.strip("|").split("|")]
        if all(re.match(r"^:?-{2,}:?$", c) for c in cells):
            continue
        rows.append(cells)
    return rows


def image_html(line, base_dir):
    m = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)$", line.strip())
    if not m:
        return None
    alt, rel = m.group(1), m.group(2)
    if re.match(r"^https?://", rel):
        raise ValueError(f"HTML 必须自包含，禁止外链图片：{rel}")
    img = (base_dir / rel).resolve()
    data = base64.b64encode(img.read_bytes()).decode("ascii")
    mime = mimetypes.guess_type(img.name)[0] or "image/png"
    return f'<p class="figure"><img alt="{html.escape(alt)}" src="data:{mime};base64,{data}"></p>'


def render_list_html(kind, payload):
    """把列表块渲染为支持嵌套的 ul/ol；续行并入上一项。"""
    entries, last = [], None
    for line in payload:
        m = re.match(r"^(\s*)(?:([-*+])|(\d+)[.、])\s+(.*)$", line)
        if m:
            indent = len(m.group(1).replace("\t", "    "))
            tag = "ol" if m.group(3) else "ul"
            last = [indent, tag, m.group(4)]
            entries.append(last)
        elif last is not None:
            last[2] += line.strip()
    if not entries:
        return ""
    base = min(e[0] for e in entries)
    parts, stack = [], []  # stack: (indent, tag, has_open_li)
    for indent, tag, text in entries:
        indent -= base
        while stack and indent < stack[-1][0]:
            top = stack.pop()
            if top[2]:
                parts.append("</li>")
            parts.append(f"</{top[1]}>")
        if stack and indent == stack[-1][0] and tag != stack[-1][1]:
            top = stack.pop()
            if top[2]:
                parts.append("</li>")
            parts.append(f"</{top[1]}>")
        if not stack or indent > stack[-1][0]:
            parts.append(f"<{tag}>")
            stack.append([indent, tag, False])
        elif stack[-1][2]:
            parts.append("</li>")
        parts.append(f"<li>{inline_html(text)}")
        stack[-1][2] = True
    while stack:
        top = stack.pop()
        if top[2]:
            parts.append("</li>")
        parts.append(f"</{top[1]}>")
    return "".join(parts)


# ---------- HTML ----------

def toc_html(items):
    out = ['<aside id="toc" class="toc">', '<div class="toc-title">目录</div>', '<ol class="toc-list">']
    for level, title, sid in items:
        cls = "toc-l2" if level == 2 else "toc-l3"
        out.append('<li class="%s"><a href="#%s">%s</a></li>' % (cls, sid, inline_html(title)))
    out.append("</ol>")
    # 目录栏自身可滚动：此链接只把目录滚回顶部，不移动正文
    out.append('<a class="toc-top" href="#toc" '
               'onclick="document.getElementById(\'toc\').scrollTop=0;return false;">'
               '↑ 回到目录顶部</a>')
    out.append("</aside>")
    return "".join(out)


def render_html(blocks, base_dir):
    out = []
    ids, toc_items = heading_ids(blocks)
    prev_img = False
    for i, (kind, payload) in enumerate(blocks):
        if kind.startswith("h") and kind[1:].isdigit():
            level = int(kind[1:])
            prev_img = False
            text = inline_html(payload)
            if level == 2:
                cls = "unit" if payload.startswith("单元") else "aux"
                out.append(f'<h2 class="{cls}" id="{ids[i]}">{text}</h2>')
            elif level == 3:
                out.append(f'<h3 id="{ids[i]}">{text}</h3>')
            else:
                out.append(f"<h{level}>{text}</h{level}>")
        elif kind == "p":
            img = image_html(payload[0], base_dir) if len(payload) == 1 else None
            if img:
                out.append(img)
                prev_img = True
                continue
            text = join_lines(payload)
            if text.startswith("来源："):
                out.append(f'<p class="src">{inline_html(text)}</p>')
            elif prev_img and text.startswith(("图 ", "原页图", "课件原页图", "图1", "图2", "图3", "图4", "图5", "图6", "图7", "图8", "图9")):
                out.append(f'<p class="caption">{inline_html(text)}</p>')
            else:
                out.append(f"<p>{inline_html(text)}</p>")
            prev_img = False
        elif kind == "bq":
            prev_img = False
            bq_kind, buf = payload
            paras, cur = [], []
            for l in buf:
                if l.strip():
                    cur.append(l)
                elif cur:
                    paras.append(cur)
                    cur = []
            if cur:
                paras.append(cur)
            if bq_kind == "case":
                body = "".join(f"<p>{inline_html(join_lines(p))}</p>" for p in paras)
                out.append(f'<div class="case">{body}</div>')
                continue
            body_parts = []
            for p in paras:
                text = join_lines(p)
                cls = ' class="meta"' if bq_kind == "law" and text.startswith(("——", "来源：")) else ""
                body_parts.append(f"<p{cls}>{inline_html(text)}</p>")
            out.append(f'<blockquote class="{bq_kind}">{"".join(body_parts)}</blockquote>')
        elif kind == "table":
            prev_img = False
            rows = table_rows(payload)
            if not rows:
                continue
            head, body = rows[0], rows[1:]
            h = "".join(f"<th>{inline_html(c)}</th>" for c in head)
            b = "".join("<tr>" + "".join(f"<td>{inline_html(c)}</td>" for c in r) + "</tr>"
                        for r in body)
            out.append(f"<table><thead><tr>{h}</tr></thead><tbody>{b}</tbody></table>")
        elif kind in ("ul", "ol"):
            prev_img = False
            out.append(render_list_html(kind, payload))
        elif kind == "code":
            prev_img = False
            out.append("<pre><code>" + html.escape("\n".join(payload[1])) + "</code></pre>")
        elif kind == "hr":
            prev_img = False
            out.append("<hr>")
    body = "\n".join(out)
    # 右下角常驻“回到顶部”：回正文顶部（目录栏固定在左侧，不受页面滚动影响）
    back_top = '<a class="back-top" href="#top" title="回到正文顶部">↑ 回到顶部</a>'
    return (toc_html(toc_items) + '\n<main class="doc" id="top">\n' + body
            + "\n</main>\n" + back_top)


# ---------- TeX ----------

def bookmark_text(text):
    r"""PDF 书签标题：去掉超链接、术语标记与加粗命令，避免 \pdfstringdef 报错。"""
    t = inline_tex(text)
    t = re.sub(r"\\url\{[^}]*\}", "", t)
    t = re.sub(r"\\textcolor\{titlefg\}\{\\textbf\{([^{}]*)\}\}\}", r"\1", t)
    t = re.sub(r"\\textbf\{([^{}]*)\}", r"\1", t)
    return t.strip()


def render_tex(blocks, base_dir):
    out = []
    ids, toc_items = heading_ids(blocks)
    toc = [r"\begin{tcolorbox}[colback=subbg,colframe=subbg,boxrule=0pt,sharp corners,"
           r"left=8pt,right=8pt,top=6pt,bottom=6pt,breakable=true]",
           r"{\large\bfseries\color{titlefg}目录}\par\vspace{0.5em}",
           r"\begin{itemize}[leftmargin=1.5em,itemsep=2pt,topsep=2pt]"]
    for level, title, sid in toc_items:
        t = inline_tex(title)
        if level == 2:
            toc.append(r"\item \textbf{\hyperlink{%s}{%s}}" % (sid, t))
        else:
            toc.append(r"\item[] {\small \hyperlink{%s}{%s}}" % (sid, t))
    toc += [r"\end{itemize}", r"\end{tcolorbox}", r"\clearpage"]
    toc_done = False
    for i, (kind, payload) in enumerate(blocks):
        if kind.startswith("h") and kind[1:].isdigit():
            level, text = int(kind[1:]), inline_tex(payload)
            if level in (2, 3):
                sid = ids[i]
                depth = 0 if level == 2 else 1
                out.append(r"\hypertarget{%s}{}\pdfbookmark[%d]{%s}{%s}"
                           % (sid, depth, bookmark_text(payload), sid))
            out.append("\\unit{%s}" % text if level == 2 else
                       "\\subhead{%s}" % text if level == 3 else
                       "\\paragraph{%s}" % text)
            if level == 1 and not toc_done:
                out.extend(toc)
                toc_done = True
        elif kind == "p":
            if len(payload) == 1:
                m = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)$", payload[0].strip())
                if m:
                    img = (Path(base_dir) / m.group(2)).resolve().as_posix()
                    out.append("\\begin{center}\\includegraphics[width=0.95\\linewidth,height=0.5\\textheight,keepaspectratio]{%s}\\\\\n{\\footnotesize\\color{notefg}%s}\\end{center}"
                               % (img, inline_tex(m.group(1))))
                    continue
            text = join_lines(payload)
            out.append("\\srcnote{%s}" % inline_tex(text) if text.startswith("来源：")
                       else inline_tex(text) + "\n")
        elif kind == "bq":
            bq_kind, buf = payload
            env = {"quote": "yuanyu", "law": "fatiao", "key": "keynote", "case": "anli"}[bq_kind]
            body = []
            for l in buf:
                if not l.strip():
                    body.append("")
                    continue
                text = l.strip()
                if bq_kind == "law" and text.startswith(("——", "来源：")):
                    body.append("\\lawmeta{%s}" % inline_tex(text))
                else:
                    body.append(inline_tex(text))
            out.append("\\begin{%s}\n%s\n\\end{%s}" % (env, "\n".join(body), env))
        elif kind == "table":
            rows = table_rows(payload)
            if not rows:
                continue
            n = max(len(r) for r in rows)
            spec = "".join(r">{\raggedright\arraybackslash}p{\dimexpr %.4f\linewidth-2\tabcolsep\relax}"
                           % (1.0 / n) for _ in range(n))
            body = []
            for i, r in enumerate(rows):
                cells = [inline_tex(c) for c in r] + [""] * (n - len(r))
                body.append(" & ".join(cells) + r" \\")
                if i == 0:
                    body.append(r"\hline")
            out.append("{\\small\\begin{longtable}{%s}\n\\hline\n%s\n\\hline\n\\end{longtable}}"
                       % (spec, "\n".join(body)))
        elif kind in ("ul", "ol"):
            env = "itemize" if kind == "ul" else "enumerate"
            items = [re.sub(r"^\s*(?:[-*+]|\d+[.、])\s+", "", l) for l in payload
                     if re.match(r"^\s*(?:[-*+]|\d+[.、])\s+", l)]
            out.append("\\begin{%s}\n%s\n\\end{%s}"
                       % (env, "\n".join("\\item " + inline_tex(t) for t in items), env))
        elif kind == "code":
            out.append("\\begin{verbatim}\n%s\n\\end{verbatim}" % "\n".join(payload[1]))
        elif kind == "hr":
            out.append("\\par\\noindent\\rule{\\linewidth}{0.4pt}\\par")
    if not toc_done:
        out = toc + out
    return "\n\n".join(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--out", required=True)
    ap.add_argument("--format", choices=["html", "tex"], default="html")
    ap.add_argument("--title", default=None)
    ap.add_argument("--templates", default=str(Path(__file__).resolve().parent.parent / "templates"))
    ap.add_argument("--pdf", action="store_true", help="tex 输出后调用 xelatex 实际编译")
    args = ap.parse_args()
    src, out = Path(args.src), Path(args.out)
    title = args.title or src.stem
    blocks = parse(src.read_text(encoding="utf-8"))
    tpl_dir = Path(args.templates)

    if args.format == "html":
        tpl = (tpl_dir / "讲义样式.html").read_text(encoding="utf-8")
        body = render_html(blocks, src.parent)
        out.write_text(tpl.replace("{{TITLE}}", html.escape(title)).replace("{{BODY}}", body),
                       encoding="utf-8", newline="\n")
        text = out.read_text(encoding="utf-8")
        external = re.findall(
            r'<(?:img|script|iframe|link|source|video|audio)[^>]*\s(?:src|href)="(?!data:)([^"]+)"', text)
        if external:
            raise SystemExit(f"自检失败：HTML 含外部资源引用 {external}")
        anchors = len(re.findall(r'id="sec-\d+"', text))
        toc_items = len(re.findall(r'<li class="toc-l[23]"><a href="#sec-\d+">', text))
        links = len(re.findall(r'<a href="https?://', text))
        if anchors != toc_items:
            raise SystemExit(f"自检失败：目录项 {toc_items} 条与锚点 {anchors} 个不一致")
        print(f"已生成自包含 HTML：{out}（无外部资源引用；目录 {toc_items} 项、锚点 {anchors} 个、"
              f"可点击外链 {links} 处；请在浏览器实际打开核对版面与跳转）。")
    else:
        tpl = (tpl_dir / "讲义模板.tex").read_text(encoding="utf-8")
        out.write_text(tpl.replace("{{TITLE}}", title).replace("{{BODY}}", render_tex(blocks, src.parent)),
                       encoding="utf-8", newline="\n")
        print(f"已生成 TeX：{out}")
        if args.pdf:
            pdf = out.with_suffix(".pdf")
            # 需编译两次：第一次写出书签文件（.out），第二次读入后 PDF 才带书签。
            # 编译失败必须报错退出：旧 PDF 可能仍在磁盘上，不能把残留文件当作本次产物。
            if pdf.exists():
                pdf.unlink()
            for run_no in (1, 2):
                try:
                    proc = subprocess.run(["xelatex", "-interaction=nonstopmode", out.name],
                                          cwd=out.parent, capture_output=True, text=True, timeout=300)
                except FileNotFoundError:
                    raise SystemExit(
                        "未找到 xelatex，未生成 PDF（TeX 源已写出）。\n"
                        "  PDF 为按需后端：需要 TeX 发行版（TeX Live / MiKTeX）并安装 ctex、tcolorbox、longtable、enumitem、hyperref。\n"
                        "  无 TeX 环境时只交付 md + HTML，不得声称已生成 PDF。")
                if proc.returncode != 0 or not pdf.exists():
                    tail = (proc.stdout or "")[-2000:] + (proc.stderr or "")[-500:]
                    raise SystemExit("xelatex 编译失败，未生成 PDF：\n" + tail)
            try:
                import fitz
                with fitz.open(pdf) as doc:
                    marks = doc.get_toc()
                    urls = sum(len(p.get_links()) for p in doc)
                print(f"已实际编译生成 PDF：{pdf}（书签 {len(marks)} 条、链接对象 {urls} 个；请逐页查看实际版面）。")
            except Exception as exc:  # 环境缺 PyMuPDF 时只报告，不影响交付
                print(f"已实际编译生成 PDF：{pdf}（未能自动读取书签：{exc}；请在阅读器中核对书签与跳转）。")


if __name__ == "__main__":
    main()
