# 自造示例课件

`示例课件_善意取得.pptx`（14 页）是为本仓库**自造**的示例课件：全部文字由 `make_courseware.ps1` 写入，不含任何第三方课件内容，页脚署名为“示例课件 · 善意取得”，作者类元数据由 `clean_meta.py` 改写为“示例课件”。

## 页面结构与对应规则

| 页 | 内容 | 用于演示的规则 |
| --- | --- | --- |
| 1 | 封面 | R5 无实质内容页，不解释 |
| 2 | 课件目录页 | R5 不解释 |
| 3 | 本讲范围（范围指令） | R12 遵循并记录，不擅自扩展 |
| 4 | 一、问题的提出 | R1 单元重构的起点 |
| 5 | 二、构成要件（法条页） | R4 条文原文块与可定位来源 |
| 6 | 要件拆解（二级项目符号） | R10 列表层级还原 |
| 7 | 三、判断流程（无图例、箭头无标注） | R7 视觉读取、R18 重绘、R19 正文写环节名 |
| 8 | 四、三种情形的后果（后果列仅底色） | R7 靠底色表达语义、D7 表格重建 |
| 9–11 | 特殊情形一／二／三（结构相同） | R6 同构页归并 |
| 12 | 补充：未覆盖的两个问题（隐藏页） | R8 隐藏页纳入并标注 |
| 13 | 空白页（仅页脚与页码） | R9 空白页省略并登记 |
| 14 | 五、思考题 | R11 逐题作答并标注 |

## 重新生成

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\make_courseware.ps1
python .\clean_meta.py .\示例课件_善意取得.pptx
```

- `make_courseware.ps1` 需要 Windows + Microsoft PowerPoint（COM）。脚本文件为 UTF-8 BOM 编码（Windows PowerShell 5.1 读取中文脚本的要求）。
- `clean_meta.py` 只用 Python 标准库，改写 `docProps/core.xml` 的 `dc:creator`、`cp:lastModifiedBy` 与 `docProps/app.xml` 的 `Company`，避免把生成机器的用户名写进示例课件。
- 使用本仓库的 skill 与脚本**不需要**运行这两个文件；示例课件已随仓库提供。
