# 广海大毕业设计（设计类·软件工程）格式检查 Skill

给广东海洋大学软件工程专业本科生毕业设计做**格式审查 + 批注建议**的 Skill。
本仓库用 Git 管理，随时可回退到任一历史版本。

## 文件结构

| 路径 | 说明 |
| --- | --- |
| `skill.md` | Skill 入口：触发条件、执行流程、参数、约束、已知局限 |
| `references/format-spec.md` | 官方《设计类》格式规范（页面/封面/声明/摘要/目录/标题/正文/图表/公式/参考文献/页码） |
| `references/software-engineering.md` | 软件工程专业补充（章节骨架、必备图表、代码规范） |
| `references/report-elements.md` | 各章内容要素清单（只缺才批注） |
| `references/checks.md` | 69 项检测清单（编号/级别/依据/实现方式/局限） |
| `scripts/check_format.py` | 检查器 + Word 批注写入（依赖 python-docx ≥ 1.2） |
| `assets/` | 官方模板：`template.docx`、带标注版 PDF（最高依据） |
| `examples/` | 演示：带缺陷的样例论文、生成脚本、批注校验脚本 |
| `examples/out/` | 演示输出：批注版 docx、校验报告、JSON |

## 用法

```bash
python scripts/check_format.py 论文.docx \
    --annotate --report 校验报告.md --json checks.json \
    --year 2027 --numbering dot
```

- `--annotate`：生成 `<原名>_批注版.docx`（只加批注，不改原文件）
- `--numbering`：`dot`（默认，`图 2.1`）/ `hyphen`（`图 2-1`）/ `auto`（不判）
- `--year`：本届届次，默认 `2027`；明年改成 2028
- `--strict`：把“建议”升级为 WARNING
- 退出码：`0` 无 ERROR；`1` 有 ERROR；`2` 文件类型不对

## 版本管理（回退）

```bash
git log --oneline                 # 看历史
git status                        # 看工作区改动
git diff                          # 看未提交的修改内容
git checkout -- 文件路径           # 撤销某个文件的未提交修改
git restore 文件路径               # 同上（新版写法）
git reset --hard <提交号>          # 整个工作区回到某次提交（会丢未提交改动！）
git revert <提交号>                # 生成一个“反向提交”，保留历史，最安全
git show <标签>:文件路径           # 只看某个版本的文件内容，不改工作区
```

打标签记录里程碑：`git tag v2.1` / `git tag -l`。
