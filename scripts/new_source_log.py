# -*- coding: utf-8 -*-
"""检索留痕：在 05_sources/ 生成一条规范核验记录骨架（R4）。

用法：
    python new_source_log.py <run目录> --name 联合国国际货物销售合同公约 --article 第1条 ^
        --tool "北大法宝 MCP get_law_article" --query "CISG 第1条" --url https://... [--date 2026-12-15]

每次检索一条记录；未取得官方文本时必须保留“未取得官方文本”结论，不得凭记忆补写。
"""
import argparse
import datetime
import re
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

TEMPLATE = """# 检索记录：{name} {article}

- 检索工具：{tool}
- 检索式：{query}
- 链接：{url}
- 核验时间：{date}

## 条文原文

（粘贴检索返回的原文；未取得官方文本时写“未取得官方文本”，并说明已尝试的来源与失败原因。）

## 版本与施行日期

- 版本／修订：
- 施行日期：
- 效力状态：现行有效／已废止／尚未生效（以检索结果为准）

## 与课件表述是否一致

（一致／不一致：指出课件位置、差异与处理决定；涉笔误按 R15 指出位置 + 疑点 + 建议修正。）
"""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("run_dir")
    ap.add_argument("--name", required=True)
    ap.add_argument("--article", required=True)
    ap.add_argument("--tool", default="待填")
    ap.add_argument("--query", default="待填")
    ap.add_argument("--url", default="待填")
    ap.add_argument("--date", default=datetime.date.today().isoformat())
    args = ap.parse_args()
    day = args.date.replace("-", "")
    safe = re.sub(r'[\\/:*?"<>|]', "", f"{args.name}_{args.article}_{day}")
    out = Path(args.run_dir) / "05_sources" / f"{safe}.md"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(TEMPLATE.format(name=args.name, article=args.article, tool=args.tool,
                                   query=args.query, url=args.url, date=args.date), encoding="utf-8")
    print(f"已生成 {out}。")


if __name__ == "__main__":
    main()
