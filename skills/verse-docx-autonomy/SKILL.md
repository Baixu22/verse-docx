---
name: verse-docx-autonomy
description: 使用 Verse DOCX Agent 在本地文件或实时协作文档中建稿、编辑、修复和验收 Word 论文。适用于复用参考格式、批量写入公式、改三线表、拆分附录、重建超链接目录、核对 Word 或 LibreOffice 分页、审核 PDF 印刷页码和送审。
metadata:
  short-description: 论文建稿、协作修复、拆稿和逐项验收
---

# Verse DOCX 自主操作

## 读取版本和参数

从任意工作目录运行。把尖括号占位符换成实际值。保留原稿，输出用未占用的新路径。PowerShell 管道用 UTF-8，末尾的 `-` 从标准输入读取 JSON。

```powershell
$VERSE_ROOT = 'C:\Users\27933\Desktop\versedocx'
$cli = Join-Path $VERSE_ROOT 'apps\docx-agent\cli.mjs'
$inputDoc = '<原稿绝对路径.docx>'
$OutputEncoding = [Text.UTF8Encoding]::new($false)
'{"op":"verse.overview"}' | node $cli read $inputDoc -
'{"op":"format.apply","path":"parameters.properties.inline"}' | node $cli catalog --new -
'{"ops":["tables.setBorders","tables.clearShading"],"path":"parameters.required"}' | node $cli catalog --new -
```

`catalog --new` 查指定操作时跳过开稿。实际可用操作用 `node $cli catalog $inputDoc` 查，单条规则用 `{"op":"verse.acceptance","param":"rules.typography"}`。多项共用的定位结构见 `$defs`。缺依赖时执行 `pnpm --dir "$VERSE_ROOT" install --frozen-lockfile --filter @verse/docx-agent`。

`read` 用 `path` 选值，用 `pick` 保留对象或各行的指定字段。超过 8,000 字符时优先缩小选择范围，必要时在命令末加 `--full`。截断摘要中的 `fullReportPath` 指向本机完整报告，可能含原稿。长请求可用 `"@<请求绝对路径.json>"` 传 UTF-8 文件。下文的 `$work` 指稿件工作目录。

## 选择入口

- **新建**　将用户提供的材料按 `verse.compose` 的 `blocks` 和 `runs` 组织。用 `node $cli edit --new "@$VERSE_ROOT\apps\docx-agent\examples\compose.json"` 预演。学位论文见 `apps/docx-agent/examples/thesis-plan.json`。参考稿用 `verse.extractStyleProfile` 取样并导出母版，再用 `verse.profileToRules` 固定条件。
- **改稿**　保存 `verse.overview` 回包的 `version`。按下表定位，核对影响范围。预演省略 `output`，再用相同版本和条件发布。三线表、公式、含图片及引用的章节迁移、目录和多轮 `node $cli session $inputDoc` 见[写入配方](references/repair-workflow.md)。
- **协作与送审**　多人编辑见[协作与恢复](references/live-collab.md)。多来源规范和盲审见[送审](references/submission.md)。维护时按 `apps/docx-agent/README.md` 运行相关回归。

## 查找和定位

`verse.find` 用 `{"text":"研究背景","regex":false}`，返回可复查的 `anchor` 和选区 `target`。原生 `find` 用 `{"select":{"type":"text","pattern":"研究背景","mode":"contains"}}`。两者的参数都放在 `args`。表、行、列、节序号从 0 起。

| 需要修改的内容 | 读取值和写入位置 |
| --- | --- |
| 文字或行内格式 | 将 `verse.find.items[i].anchor` 放在步骤的 `anchor`，或把选区放入 `args.target`，二选一 |
| 段距、缩进 | `verse.paragraphs.items[i].nodeId` 传给 `format.paragraph.setSpacing` 等的 `args.blockId` |
| 样式引用、整块删除 | `styles.paragraph.setStyleRef` 和 `blocks.delete` 用 `target:{kind:"block",nodeType:"heading",nodeId:"<块ID>"}`，按实际类型填写 |
| 表格 | `verse.tables` 的 `tableNodeId` 给 `nodeType:"table"`，也可在支持块目标的表操作中用 `target:{tableOrdinal:0}` |
| 单元格 | `cells[i].cellNodeId` 给 `nodeType:"tableCell"`，或用 `target:{tableOrdinal:0,row:0,column:0}`。`blockIds` 仅标识格内段落。嵌套表若返回空 ID，停止按序号写入 |

## 判断验收结果

按[规则速查卡](references/acceptance-rules.md)在编辑前固定条件。以完整回包为准。

1. 文件 `edit` 检查 `checks.ok`，核对目标、相邻内容和 `saveDifferences`。只有 `status:"saved"` 才已发布。`details:true` 展开样本和观测值。`set*` 操作默认跳过修订号未变的 `NO_OP`，见 `skippedNoop`。可在整批或单步设 `onNoop:"skip"` 或 `"fail"`，单步优先。
2. `read verse.acceptance` 要求 `result.ok:true`，且 `result.failed`、`result.unknown` 均为 0。
3. `read verse.submissionCheck` 核对 `result.automatedOk`、`missingRules`、`stageMissing`、`unresolved` 和 `manualChecks`。人工项待核时记录未决项，另附签核证据。

以下数组可直接作为 `edit.after`，按稿件替换标题和级别。

```json
[{"op":"verse.acceptance","args":{"rules":[{"id":"intro","kind":"outline","args":{"items":[{"text":"研究背景","level":1}],"order":"subsequence"}}]},"path":"ok","expect":true}]
```
