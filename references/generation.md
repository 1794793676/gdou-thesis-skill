# 从论文材料生成 DOCX

使用 Python 3.10 或更新版本，安装 `python-docx>=1.2,<2`。
输入为 UTF-8 JSON，也支持带 BOM 的 UTF-8。示例数据见 [examples/thesis.json](../examples/thesis.json)。
示例展示字段结构，参考文献和篇幅需根据实际课题补全。

```bash
python scripts/generate_docx.py thesis.json out/论文.docx
python scripts/check_format.py out/论文.docx --year 2027 --report out/校验报告.md --json out/checks.json
```

生成器创建新的 DOCX，目标路径已存在时会报错。生成器退出码 `0` 表示 DOCX 已写出，
`2` 表示输入、素材或输出有误。是否达到提交要求请查看检查结果和实际分页。

## JSON 字段

| 字段 | 内容 |
| --- | --- |
| `cover` | 对象。必填 `title_cn`、`title_en`、`student`、`student_id`、`college`、`class_name`、`major`、`degree`、`advisor`、`advisor_title` 和 `month`。月份填 1–12 的整数，学号填字符串以保留前导零。可选 `year`（四位整数，默认 2027）、`subtitle_cn`、`co_advisor`、`co_advisor_title`。中文主标题最多 30 个非空白字符。 |
| `declaration` | 可选对象。填 `signature`（本人签名图片路径）和 `date`（`YYYY-MM-DD`）。未提供时保留官方模板上的签名和日期位置，留待本人补齐。 |
| `abstract_cn`、`abstract_en` | 各为对象。用 `paragraphs` 字符串数组写正文，用 `keywords` 字符串数组给出 3–5 个关键词。标签、分隔符和段落排版由脚本处理。中文设计总说明至少 500 个汉字。 |
| `chapters` | 对象数组。每章含 `title` 和依照正文顺序排列的 `blocks`。章节标题直接填写文字。 |
| `references` | 按首次引用顺序排列的 GB/T 7714-2015 条目字符串数组。脚本添加 `[n]`，条目中保留 `[J]`、`[M]` 等文献类型标识。正文引用使用 `[1]`、`[1,2]` 或 `[1-3]`，导出时转为上标。 |
| `acknowledgments` | 致谢文字段落的字符串数组。 |
| `appendices` | 可选对象数组，每项包含 `title` 和 `blocks`，按顺序编为 A、B 等。 |

## 正文块

| `type` | 其他字段 | 排版 |
| --- | --- | --- |
| `paragraph` | `text` | 正文宋体小四、两端对齐、首行缩进两字符、固定 20 磅。每个块对应一个段落。 |
| `heading` | `level`（整数 2 或 3）、`text` | 自动添加 `1.1`、`1.1.1` 等序号。三级标题应跟在二级标题之后。 |
| `figure` | `path`、`caption` | 插入 PNG/JPEG。保持比例，限制在版心内，图题置于下方。 |
| `table` | `caption`、`headers`（字符串数组）、`rows`（每行是同列数的字符串数组） | 生成可编辑三线表，表题置于上方，表头跨页重复。 |
| `equation` | `text`（单行，可用 Unicode 数学符号） | 居中显示公式文字，右侧自动加编号。分式等复杂公式可在 Word 中用公式编辑器补排。 |
| `code` | `text`（允许换行） | 保留缩进，使用 Times New Roman 小四及固定 20 磅行距。 |

图片和签名的相对路径均以 JSON 文件所在目录为基准，也可提供绝对路径。
同一章内，图、表、公式分别连续编号；例如 `图 2.1`、`表 2.1` 和 `（2.1）`。
附录内采用 `图A.1`、`表A.1` 和 `A.1` 小节编号。文中提及的图表编号需与输出一致。

## 交付前检查

- 生成器写入 Word 的三级目录域和页码域。打开文档后更新**整个目录**，让 Word 根据实际分页计算目录页码。
- 各部分的首页页眉沿用带标注模板中的部分标题（如英文设计总说明首页的 `INTRODUCTION`）。续页按奇偶页设置页眉。
- 封面保留官方校徽、题目框和信息栏，适当压缩行距与空白以容纳多行标题。仍需在 Word 中查看封面是否保持一页。
- 检查报告的目录待更新提示、篇幅、章节和参考文献。实际提交至少需要 10,000 字正文、10 篇参考文献及其中 2 篇外文。样例只演示生成流程。
- 检查分页、图片清晰度、图题跟图、跨页续表题和本人签名。复杂表格、复杂公式、脚注、修订与批注需要从原件迁移或在 Word 中处理。
