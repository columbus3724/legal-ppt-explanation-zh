# -*- coding: utf-8 -*-
"""页图渲染：PPTX 经本机 PowerPoint 逐页导出 PNG；PDF 经 PyMuPDF 逐页渲染 PNG。

用法：
    python render_pages.py <课件.pptx> --out <run目录>/01_parsed [--pages 6-15] [--width 1600]
    python render_pages.py <讲义.pdf>  --out <run目录>/01_parsed [--pages 6-15] [--dpi 150]

PPTX 路径依赖本机 Microsoft PowerPoint（COM，只读打开原件，不写回）。
无 PowerPoint 环境时按 references/03 降级：说明缺失条件，不得声称已渲染。
渲染后必须回看实际页面，不能只看文本。
"""
import argparse
import subprocess
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")


def parse_pages(spec, total):
    if not spec:
        return list(range(1, total + 1))
    pages = []
    for chunk in spec.split(","):
        if "-" in chunk:
            a, b = chunk.split("-", 1)
            pages.extend(range(int(a), int(b) + 1))
        else:
            pages.append(int(chunk))
    return [p for p in pages if 1 <= p <= total]


def render_pptx(src, pages_dir, spec, width):
    pages_dir = Path(pages_dir)
    page_list = parse_pages(spec, 100000) if spec else []
    ps = (
        "$ErrorActionPreference='Stop';"
        "$app = New-Object -ComObject PowerPoint.Application;"
        "try {"
        f"  $pres = $app.Presentations.Open('{src}', $true, $false, $true);"
        "  Write-Output ('TOTAL ' + $pres.Slides.Count);"
        f"  $h = [int][Math]::Round({width} * $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth);"
        "  $pages = @(" + (",".join(map(str, page_list)) if page_list else "") + ");"
        "  if ($pages.Count -eq 0) { $pages = 1..$pres.Slides.Count };"
        "  foreach ($i in $pages) {"
        f"    $png = Join-Path '{pages_dir}' ('p{{0:000}}.png' -f $i);"
        f"    $pres.Slides.Item($i).Export($png, 'PNG', {width}, $h);"
        "    Write-Output ('PNG ' + $i)"
        "  }"
        "  $pres.Close()"
        "} finally { $app.Quit() }"
    )
    try:
        proc = subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                              capture_output=True, text=True, timeout=900)
    except FileNotFoundError:
        raise SystemExit(
            "未找到 powershell，无法通过 COM 调用 PowerPoint 导出页图。\n"
            "  PPTX 页图渲染需要 Windows + Microsoft PowerPoint。\n"
            "  无该环境时按 references/03 降级：用阅读器逐页截图，并在交付说明写明未渲染。")
    print(proc.stdout.strip())
    if proc.returncode != 0:
        raise SystemExit(
            "PowerPoint 导出页图失败（需已安装 Microsoft PowerPoint）：\n"
            + (proc.stderr or proc.stdout)
            + "\n无 PowerPoint 时按 references/03 降级：用阅读器逐页截图，不得声称已渲染。")
    total_line = [l for l in proc.stdout.splitlines() if l.startswith("TOTAL ")]
    total = int(total_line[0].split()[1]) if total_line else 0
    if not any(pages_dir.glob("p*.png")):
        raise RuntimeError("未产生任何页图，导出未实际完成。")
    return total


def render_pdf(src, pages_dir, spec, dpi):
    try:
        import fitz  # PyMuPDF，仅 PDF 输入时需要
    except ImportError:
        raise SystemExit(
            "渲染 PDF 页图需要 PyMuPDF，当前环境未安装。\n"
            "  安装：pip install pymupdf\n"
            "  或按 references/03 的降级方案：用阅读器逐页截图，不得声称已渲染。")
    doc = fitz.open(src)
    for idx in parse_pages(spec, len(doc)):
        doc[idx - 1].get_pixmap(dpi=dpi).save(pages_dir / f"p{idx:03d}.png")
    return len(doc)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--out", required=True)
    ap.add_argument("--dpi", type=int, default=150, help="PDF 渲染分辨率")
    ap.add_argument("--width", type=int, default=1600, help="PPTX 导出页图像素宽")
    ap.add_argument("--pages", default=None, help="如 6-15 或 1,3,5")
    args = ap.parse_args()
    src = Path(args.src).resolve()
    pages_dir = Path(args.out).resolve() / "pages"
    pages_dir.mkdir(parents=True, exist_ok=True)

    if src.suffix.lower() == ".pptx":
        total = render_pptx(str(src), str(pages_dir), args.pages, args.width)
    else:
        total = render_pdf(src, pages_dir, args.pages, args.dpi)
    n = len(list(pages_dir.glob("p*.png")))
    print(f"源共 {total} 页；{pages_dir} 现有页图 {n} 张。请逐页回看实际页面，不能只看文本。")


if __name__ == "__main__":
    main()
