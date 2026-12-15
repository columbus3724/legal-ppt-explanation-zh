# -*- coding: utf-8 -*-
"""改写 PPTX 的作者类元数据，避免把生成机器的用户名写进示例课件。

用法：
    python clean_meta.py <课件.pptx> [--author 示例课件]

只改写 docProps/core.xml 的 dc:creator 与 cp:lastModifiedBy，以及 docProps/app.xml 的
Company 字段；其余内容原样复制，不重新压缩页面内容。只用标准库。
"""
import argparse
import re
import shutil
import zipfile
from pathlib import Path

CORE = "docProps/core.xml"
APP = "docProps/app.xml"


def patch_core(xml: str, author: str) -> str:
    xml = re.sub(r"(<dc:creator>).*?(</dc:creator>)", r"\g<1>" + author + r"\g<2>", xml, flags=re.S)
    xml = re.sub(r"(<cp:lastModifiedBy>).*?(</cp:lastModifiedBy>)", r"\g<1>" + author + r"\g<2>", xml, flags=re.S)
    return xml


def patch_app(xml: str) -> str:
    return re.sub(r"(<Company>).*?(</Company>)", r"\g<1>\g<2>", xml, flags=re.S)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--author", default="示例课件")
    args = ap.parse_args()

    src = Path(args.pptx)
    tmp = src.with_suffix(".tmp.pptx")
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == CORE:
                data = patch_core(data.decode("utf-8"), args.author).encode("utf-8")
            elif item.filename == APP:
                data = patch_app(data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)
    shutil.move(str(tmp), str(src))
    print(f"已改写元数据：{src}（作者 → {args.author}）")


if __name__ == "__main__":
    main()
