# legal-ppt-explanation-zh

把过于简略的法学课件展开为可复习讲义的 Agent Skill：结构探查 → 文字层抽取 → 页图渲染 → 页码映射 → 分块撰写 → 自包含 HTML 渲染 → 验收。默认交付 Markdown 源 + 离线可读 HTML，法条引用必须检索核实、禁止凭记忆默写。

PDF 仅在用户明确要求且本机环境支持时生成；Word 不作默认选项。

## 目录约定

| 路径 | 内容 |
| --- | --- |
| `skill/legal-ppt-explanation-zh/` | skill 本体（`SKILL.md` + `references/` 六件 + `README.md`），自包含、可整体拷贝 |
| `templates/` | 讲义模板：`讲义模板.md`（单元骨架）、`讲义样式.html`（自包含 HTML 模板）、`讲义模板.tex`（可选 XeLaTeX 后端） |
| `scripts/` | 预处理与渲染脚本（Python 3，仅标准库 + 按需可选依赖），详见下表 |
| `examples/` | 自造示例课件与由它产出的最小典范样例（讲义 md + 自包含 HTML + 说明） |
| `docs/design/` | 移植设计（实施依据） |
| `docs/upstream/` | 上游来源与差异：`UPSTREAM.md`（来源、sha、校验方式、diff 结论、同步记录）、`mapping.md`（章节级移植映射） |
| `docs/decisions/` | 关键取舍记录（ADR-0001～0004） |
| `docs/preferences/` | `NOTES.md`：跨任务稳定的用户偏好，任务开始时读 |
| `assets/` | **本地存放原始课件的位置，不入库**（已在 `.gitignore` 中）；任务时复制到 run 的 `00_input/` 再转换 |
| `runs/YYYY-MM-DD_<主题>/` | 一次任务一个目录：`00_input` `01_parsed` `02_plan` `03_draft` `04_output` `05_sources` `progress.md`；过程证据不入库 |

## 使用流程

1. 任务开始时先读 `docs/preferences/NOTES.md`，再读 `skill/legal-ppt-explanation-zh/SKILL.md`（含 R1–R22 硬规则）与对应 `references/`。
2. 把课件放进本地 `assets/课件/`（只读），建 run 目录并复制到 `00_input/`。
3. 依次执行：结构探查 → 文字层抽取 → 页图渲染 → 页码映射 → 分块撰写 → 渲染交付 → 验收。
4. 引用任何法条前必须检索核实并留痕到 `05_sources/`，禁止凭记忆写条文原文。
5. 渲染后运行 `verify_delivery.py` 做双向核验与实物统计，交付说明和验收记录中的数量一律引用统计结果（R21）；正文分段与分类层次按 R22 执行。

## 环境与可选依赖

| 能力 | 是否必需 | 说明 |
| --- | --- | --- |
| Python 3.8+ | 必需 | 脚本只用标准库（`zipfile`、`xml.etree`、`hashlib` 等），无需安装第三方包即可完成 PPTX 探查、抽取、表格底色导出、页码映射与 md → HTML 渲染 |
| Microsoft PowerPoint（Windows） | PPTX 页图渲染时需要 | `render_pages.py` 通过 COM 只读打开课件并逐页导出 PNG；无该环境时按 `references/03` 降级（用阅读器逐页截图），脚本会明确报错而不是假装已渲染 |
| PyMuPDF（`pymupdf`） | 可选 | 仅在输入为 PDF（页图渲染、文字抽取）或需要自动读取 PDF 书签时使用；缺失时脚本给出安装指引 |
| TeX 发行版（`xelatex` + ctex 等） | 可选 | 仅在用户明确要求 PDF 时使用；缺失时只交付 md + HTML，并说明缺什么、怎么装 |

所有脚本的路径都通过参数传入，不写死任何机器路径；可选能力缺失时一律"说明缺什么、怎么装"，不静默降级、不声称已生成。

## 脚本

所有脚本只写 run 目录，不修改 `assets/` 原件。

| 脚本 | 用途 | 示例 |
| --- | --- | --- |
| `probe_pptx.py` | 22 项结构探查 → `probe.json` + `结构清单.md` | `python scripts/probe_pptx.py <课件.pptx> --out <run>/01_parsed` |
| `extract_text.py` | 文字层抽取与清洗（去页脚噪声、符号字体项目符号还原） | `python scripts/extract_text.py <课件.pptx> --out <run>/01_parsed/text` |
| `extract_table_shading.py` | 导出表格单元格底色与文字矩阵（配合 R7 视觉读取） | `python scripts/extract_table_shading.py <课件.pptx> --pages 3-5 --out <run>/01_parsed/表格底色重建.md` |
| `render_pages.py` | 页图渲染（PPTX 经 PowerPoint `Slide.Export` 出 PNG；PDF 由 PyMuPDF 渲染） | `python scripts/render_pages.py <课件.pptx> --out <run>/01_parsed --pages 1-10` |
| `new_mapping.py` | 由 probe 生成页码映射表骨架（含空白页／隐藏页／同构页登记） | `python scripts/new_mapping.py <run>/01_parsed/probe.json` |
| `new_source_log.py` | 检索留痕骨架 → `05_sources/` | `python scripts/new_source_log.py <run> --name <规范简称> --article 第1条` |
| `convert_md.py` | md → 自包含 HTML（暖纸色衬线风格、左侧常驻目录、网址自动成链接、`==术语==` 标记、h4 分类标题与嵌套列表）；`--format tex --pdf` 走 XeLaTeX 出带书签的 PDF（自动编译两次） | `python scripts/convert_md.py <讲义.md> --out <讲义.html>` |
| `verify_delivery.py` | 交付物双向核验（图片引用有效 + “声称重绘/见图/见表/图例表”处有实物）与实物统计（图片、SVG、表格、各类块、目录项），输出 Markdown 报告 | `python scripts/verify_delivery.py <讲义.md> --out <核验报告.md>` |

## examples

`examples/` 中的课件是**为本仓库自造的示例课件**，不含任何第三方课件内容；典范样例讲义由它产出，用于演示完整流程与验收口径：

| 路径 | 内容 |
| --- | --- |
| `examples/自造课件/` | 自造示例课件（PPTX）及其结构说明 |
| `examples/典范样例/` | 由示例课件产出的核心讲义（md + 自包含 HTML）、交付说明与验收记录 |
| `examples/样例说明.md` | 样例产出过程、可复核指标与复现命令 |

## 与上游的关系

本 skill 移植自上游 `ppt-explanation-zh`（SakuyaInazaki/SKILL），学科差异集中在 `SKILL.md` 差异段与 `references/`；上游来源、sha 校验与正式 diff 结论见 [docs/upstream/UPSTREAM.md](docs/upstream/UPSTREAM.md)，章节级映射见 [docs/upstream/mapping.md](docs/upstream/mapping.md)。

上游该目录未声明许可证，因此本仓库不随附其原文快照；skill 本体为移植派生作品，front matter 保留 `derived_from` 溯源字段。转载或改编本仓库前，请自行确认上游原文的可用范围。

## 许可

本仓库按用途分层授权：

| 范围 | 许可 | 文件 |
| --- | --- | --- |
| 代码：`scripts/`、`templates/` 中的脚本与样式、`examples/自造课件/` 的生成脚本、示例产物 | MIT | [LICENSE](LICENSE) |
| 文档与讲义内容：`skill/`、`docs/`、Markdown 模板、`examples/` 下的说明与讲义正文 | CC BY-NC-SA 4.0 | [LICENSE-docs](LICENSE-docs) |

`skill/legal-ppt-explanation-zh/` 中派生自上游的机制条款，其原始权利仍属上游作者；本仓库的许可只覆盖新增与改写部分，不构成对上游原文的再许可。
