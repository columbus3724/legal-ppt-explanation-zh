# 上游来源与同步记录

本文件记录 `legal-ppt-explanation-zh` 的上游源头、校验方式、diff 结论与同步流程。修改 skill 本体前先读本文件与 `mapping.md`；上游更新后按 §5 处理。

## 1. 上游身份

| 项 | 内容 |
| --- | --- |
| 仓库 | <https://github.com/SakuyaInazaki/SKILL> |
| 路径 | `ppt-explanation-zh/SKILL.md` |
| 分支 | `main` |
| 原始地址 | <https://raw.githubusercontent.com/SakuyaInazaki/SKILL/main/ppt-explanation-zh/SKILL.md> |
| 移植基线 blob sha | `c7d43ab91ec9f33d199ade1846bfa5195957d0b2`（42 967 字节，397 行，含尾部 2 行标记） |
| 上游定位 | 面向计算机／人工智能学科的课件讲解 skill，单文件 SKILL.md，11 个功能块 |

**许可提示**：上游仓库未声明许可证（GitHub API 返回 `license: null`）。因此本仓库**不随附上游原文快照**，只记录来源、sha 与差异结论；需要逐字对照时按 §2 自行获取并校验。

## 2. 获取与校验

从原始地址下载后，按 git 的 blob 哈希算法计算 sha1，与上面的基线 sha 比对：

```python
# 仅用标准库；把路径换成下载后的文件位置
import hashlib, pathlib
b = pathlib.Path("upstream_skill.md").read_bytes()
print(hashlib.sha1(b"blob %d\0" % len(b) + b).hexdigest())
```

校验通过即确认拿到的是移植基线版本；不一致说明上游已更新，按 §5 处理。

## 3. 正式 diff：上游基线 vs 一次本地安装副本

移植前曾把上游基线与一份本地安装副本逐行比对（两侧统一归一化换行为 LF，同步窗口 3）。结论：两者**换行均为 LF、均无 BOM**，字节差 138 来自实际内容改动，共 3 处。

| # | 位置 | 上游 | 本地副本 | 性质 |
| --- | --- | --- | --- | --- |
| D1 | front matter `description` | 只有"当用户希望理解、学习、深入研究大学课程课件……时使用这个 skill。" | 增写触发词（"讲解师""用讲解师讲解一下 PPT"等） | 本地增强触发，机制条款无改动 |
| D2 | front matter 末行 | 无该字段 | 增 `agent_created: true` | 本地新增元数据字段，不影响正文机制 |
| D3 | 文件尾部 | 保留 `<!-- OB-S:… -->` 与 `OB-S:…` 两行及一个结尾空行 | 两行及空行被删除 | 安装时剥离的混淆标记，无语义 |

**结论**：本地安装副本 = 上游基线 + 触发词增强 + `agent_created` 字段 − 混淆标记；**章节结构、强制执行条款、页型规则、验收条款等机制内容无任何文字差异**。因此：

- 移植基线取上述 sha 对应的上游版本；本地安装副本仅作辅助参照，不作为基线，也不随仓库分发。
- 上游 description 的触发词增强（D1）与本项目无关——法学版有自己的触发词，见 `skill/legal-ppt-explanation-zh/SKILL.md` front matter。

## 4. 本地派生关系

| 项 | 内容 |
| --- | --- |
| 派生文件 | `skill/legal-ppt-explanation-zh/SKILL.md` + `references/` 六件 |
| 溯源字段 | front matter `derived_from: ppt-explanation-zh@c7d43ab91ec9f33d199ade1846bfa5195957d0b2` |
| 差异清单 | `docs/upstream/mapping.md`（章节级：保留／改写／删除／新增） |
| 差异原则 | 保持上游章节骨架与章节标题；法学差异集中在"硬规则速查""规范检索与效力核查""课件页型专用解释规则""输出要求与结构"与 `references/` |

`mapping.md` 的每一行都指向本地文件的实际行号，上游侧行号指上述基线版本。核对结果：上游 41 个章节标题全部可在映射表中找到归属（其中 2 处标"删除"：代码页、数学表达与 LaTeX 规范）；本地 49 个标题 = 39 个上游来源 + 10 个新增，10 个新增全部标注为"新增"。

## 5. 同步机制

上游更新后按下列顺序处理，不跳步：

1. 重新从原始地址获取上游 SKILL.md，按 §2 重算 blob sha1，与 GitHub 页面显示的 sha 核对。
2. 与上一版基线比对：只对本次变更的段落做处理，不整体重写本地文件。
3. 按 `mapping.md` 逐行复核：上游新增／改写的章节，本地是否有对应落点；本地"删除"的章节是否被上游重新启用。
4. 在本文件 §6 追加一条同步记录，写清：同步日期、上游新 sha、变更章节、本地处理方式、未处理项及原因。
5. 若上游改动涉及本地"硬规则"或 `references/`，同步更新 `docs/design/` 设计文档与 `examples/` 中的典范样例，避免设计与产物不一致。

## 6. 同步记录

| 日期 | 上游 sha | 变更内容 | 本地处理 | 未处理项 |
| --- | --- | --- | --- | --- |
| 2026-12-15 | `c7d43ab91ec9f33d199ade1846bfa5195957d0b2` | 首次基线与正式 diff | 记录基线与差异；补 `mapping.md`；确认机制条款零差异 | 本阶段不向上游提交 PR（方案 §1.2 非目标） |

## 7. 可移植性复核（2026-12-15）

| 复核项 | 方法 | 结论 |
| --- | --- | --- |
| 章节级映射 | 脚本比对：上游 41 个标题、本地 49 个标题是否全部命中 `mapping.md` | 两侧均 0 条遗漏；表 §1 共 52 行（41 上游标题 + front matter + 10 新增），标"新增"10 行、标"删除"2 行，与"39 来源 + 10 新增 = 49"自洽 |
| skill 目录可移植性 | 拷到空目录后重跑引用对账与绝对路径扫描 | 8 个文件齐全；`SKILL.md` 引用的 6 个 `references/*.md` 缺失 0 个；绝对路径命中 0 处；LF、无 BOM |
| 本地硬依赖 | 检索 `scripts/`、`templates/`、`docs/` 的引用方式 | 无硬依赖：`runs/`、`docs/preferences/NOTES.md`、`templates/` 均为产物落位约定或可选加速器，缺失时按降级方案执行 |

过程证据（页码映射表、存疑清单、检索留痕、验收记录）按 `.gitignore` 留在 `runs/`，不入库。
