# 广海大毕业设计（设计类·软件工程）DOCX 生成与格式检查

按广东海洋大学官方设计类模板，把文稿和图表生成可编辑的 Word DOCX。也可以将已有论文重新排版为新文件，
或检查现有 DOCX 并生成 Word 批注和检查报告。支持 Codex 和 DSH。

- 判定依据：`assets/` 官方《设计类》带标注版模板 + `assets/校教务〔2026〕36号.md`（校级文件，逐条确认后并入）
- 检测项：**6 类 99 项**（详见 `references/checks.md`）

## 在 Codex 中使用

在 Codex 中打开本仓库，仓库内的 `.agents/skills/` 会提供 `$gdou-thesis-design-format`。
装好依赖后，打开新会话并输入：

> $gdou-thesis-design-format 用我提供的文稿、图表和参考文献，按广海大软件工程毕业设计模板生成 DOCX，运行检查并给我结果。

需要给电脑上的其他项目共用时，将根目录的 `SKILL.md`、`references/`、`scripts/` 和
`assets/` 一起放到 `~/.agents/skills/gdou-thesis-design-format/`（Windows 为
`%USERPROFILE%\.agents\skills\gdou-thesis-design-format\`），再开一个 Codex 会话。

## 生成 DOCX

Codex 会把你的材料整理成 JSON，再运行生成器和检查器。也可以直接在命令行试用：

```bash
python -m pip install "python-docx>=1.2,<2"
python scripts/generate_docx.py examples/thesis.json out/论文示例.docx
python scripts/check_format.py out/论文示例.docx --year 2027 --report out/校验报告.md --json out/checks.json
```

生成器沿用官方封面及原创性声明，自动安排各节、页眉和页码域，并处理章节与图表编号、可编辑三线表、引文上标。
请在 Word 中更新整个目录，让 Word 根据文档的实际分页计算目录页码。篇幅和真实参考文献等内容要求会在报告中列出。
示例仅演示输入和排版，预期会报告参考文献和篇幅不足。生成器使用新文件路径，已有文件会保留。
输入字段见 [生成输入说明](references/generation.md)。

## 文件结构

| 路径 | 说明 |
| --- | --- |
| `SKILL.md` | Skill 入口：触发条件、执行流程、参数、约束、已知局限 |
| `references/format-spec.md` | 格式规范（页面/封面/声明/摘要/目录/标题/正文/图表/公式/参考文献/页码/字数） |
| `references/software-engineering.md` | 软件工程专业补充（章节骨架、必备图表、代码规范） |
| `references/report-elements.md` | 各章内容要素清单（已写到的章不给批注） |
| `references/school-2026-rules.md` | 校教务〔2026〕36号 与模板的差异、逐条确认结果 |
| `references/checks.md` | 99 项检测清单（编号/级别/依据/实现方式/已知局限） |
| `scripts/check_format.py` | 检查器 + Word 批注写入（依赖 python-docx ≥ 1.2） |
| `scripts/generate_docx.py` | 根据 JSON 和官方 Word 模板生成 DOCX |
| `references/generation.md` | 生成流程、JSON 字段和交付检查 |
| `.agents/skills/` | Codex 仓库级 Skill 入口 |
| `assets/` | 官方模板 `template.docx`、带标注版 PDF、校教务〔2026〕36号原文 |
| `examples/` | 演示：带缺陷的样例论文、生成脚本、批注校验脚本 |
| `examples/out/` | 演示输出：批注版 docx、校验报告、JSON |

## 检查并添加批注

```bash
python scripts/check_format.py 论文.docx \
    --annotate --report 校验报告.md --json checks.json \
    --year 2027 --min-words 10000 --numbering dot
```

| 参数 | 默认 | 说明 |
| --- | --- | --- |
| `--annotate` | 关 | 生成 `<原名>_批注版.docx`（批注挂在对应段落/表格/章标题上） |
| `--report` / `--json` | 关 | 输出 Markdown 报告 / JSON 结果 |
| `--year` | `2027` | 本届届次；明年改数字即可（封面、页眉、批注文案一处生效） |
| `--min-words` | `10000` | 正文主体最少字数（工学·计算机类）；其他门类可用 8000 |
| `--numbering` | `dot` | `dot`＝`图 2.1`（官方模板）/ `hyphen`＝`图 2-1` / `auto`＝不判 |
| `--strict` | 关 | 把“建议”升级为 WARNING |
| `--max-per-code` | `4` | 重复型问题每类最多批注几条（完整清单始终进报告） |

退出码：`0` 无 ERROR；`1` 有 ERROR；`2` 文件类型不对。

## 判定标准要点

- **封面**：用官方模板封面页；`2027届`；中文题目黑体加粗二号 22pt、**≤30 字**；英文题目 TNR 三号 16pt 不加粗；
  个人信息仿宋小三 15pt；不得出现“答辩时间”行；首页不显示页码。
- **原创性声明**：必备页，位于封面之后、设计总说明之前。
- **摘要**：标题**只认“设计总说明 / INTRODUCTION”**；设计总说明 ≥500 字（用“摘要”标题则 300~500 字）；
  摘要不含图表、用第三人称；关键词 3~5 个、全角分号、末词无标点。
- **目录**：黑体三号加粗居中、独立成页、列至三级、每项带页码；目录页下方不显示页码。
- **标题**：一二级黑体四号、三级黑体小四；段前段后各 **0.5 行**、固定 20 磅、**黑色**、**顶格**、
  **末尾不加标点**、用 `1 / 1.1 / 1.1.1` 编号；**标题上不得用引文标注**。
- **正文**：宋体小四、首行缩进 2 字符、两端对齐、固定 20 磅；正文主体 **≥1 万字**；
  分述序号 ⑴① 后不加标点；年份写全。
- **图/表**：图题在图下、表题在表上，宋体五号居中、序号与标题空一格；编号用 `图 2.1` / `表 3.1`（点号）；
  推荐三线表、表内不得“同上/同左”；跨页表重复表头并标“续表 x.y”；长表需在正文首次提及之后。
- **附录**：图 `图A.1`、表 `表B.1`、章节 `A.1`（带点写法）；致谢与附录正文的字号不检查。
- **参考文献**：GB/T 7714-2015 顺序编码制；**≥10 篇、外文 ≥2 篇（不足为 ERROR）**；
  超 3 位作者用“，等 / , et al.”；正文引文 `[n]` 须**上标**。
- **页码**：封面无 → 设计总说明/INTRODUCTION 大写罗马数字 → 目录无 → 正文起阿拉伯数字从 1 开始。

## 在 DSH 里安装

DSH 只从固定的几个目录扫描 skill：

| 优先级 | 来源 | 路径 |
| --- | --- | --- |
| 100 | project-dsh | `<项目根>/.dsh/skills` |
| 400 | user-dsh | `~/.dsh/skills` |
| 500 | user-agents | `~/.agents/skills` |

安装 = 把本仓库的 `SKILL.md` + `references/` + `scripts/` + `assets/` 复制到
`~/.dsh/skills/gdou-thesis-design-format/`，目录里必须有 `SKILL.md`（大写），
frontmatter 至少包含 `name` 与 `description`。装好后新开会话即可在 skill 目录里看到它。

```powershell
$dst = "$env:USERPROFILE\.dsh\skills\gdou-thesis-design-format"
New-Item -ItemType Directory -Force $dst | Out-Null
Copy-Item .\SKILL.md, .\README.md, .\references, .\scripts, .\assets -Destination $dst -Recurse -Force
```

更新：`git pull` 后重新执行上面的复制。

## 已知局限（不自动检查）

- 检测是启发式的：靠样式名、编号正则、字体解析判断，不是 Word 渲染结果。
- 需人工/渲染核对：图与图题是否同页、表内数字是否上下对齐、孤字成行/孤行成页、坐标图量名称与单位、
  分图 (a)(b) 位置、页末注释规范、简体字校验。
- 公式编辑器（OMML）插入的公式文本取不到，公式相关判定可能漏检。
- 三线表边框若定义在表格样式或单元格上，可能判不准 → 退化为“建议人工确认”。
- 批注默认每类最多 4 条，完整清单在报告里；要全部批注用 `--max-per-code 99`。

## 版本管理（回退）

```bash
git log --oneline                 # 看历史
git status                        # 看工作区改动
git diff                          # 看未提交的修改内容
git restore 文件路径               # 撤销某个文件的未提交修改
git reset --hard <提交号>          # 整个工作区回到某次提交（会丢未提交改动！）
git revert <提交号>                # 生成“反向提交”，保留历史，最安全
git show <标签>:文件路径           # 只看某个版本的文件内容，不改工作区
```

打标签记录里程碑：`git tag v2.1` / `git tag -l`。
