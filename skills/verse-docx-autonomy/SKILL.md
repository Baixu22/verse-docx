---
name: verse-docx-autonomy
description: 使用 Verse DOCX Agent 在本地文件或实时协作文档中建稿、编辑、修复和验收 Word 论文。适用于复用参考 DOCX 格式、批量写入原生公式和三线表、校对引文、精确分页及送审。
metadata:
  short-description: 论文建稿、协作修复和 Word 逐项验收
---

# Verse DOCX 自主操作

## 从任意工作目录开始

安装时确定仓库路径。输入、输出和临时 JSON 用仓库外的绝对路径。保留原稿，输出用未占用的新文件名。PowerShell 的中文请求先写成 UTF-8，再用 `@文件` 传入，避免 `echo` 管道转码。

```powershell
$VERSE_ROOT = 'C:\Users\27933\Desktop\versedocx'
$cli = Join-Path $VERSE_ROOT 'apps\docx-agent\cli.mjs'
$work = (New-Item -ItemType Directory -Path (Join-Path $env:TEMP ([guid]::NewGuid()))).FullName
$inputDoc = 'D:\论文\原稿.docx'
$request = Join-Path $work 'read.json'
[IO.File]::WriteAllText($request, '{"op":"verse.overview"}', [Text.UTF8Encoding]::new($false))
node $cli read $inputDoc "@$request"
node $cli catalog $inputDoc
```

缺依赖时用 `pnpm --dir "$VERSE_ROOT" install --frozen-lockfile --filter @verse/docx-agent`。`catalog` 按读写列出操作，查参数传 `{"op":"format.apply"}`，查单条规则传 `{"op":"verse.acceptance","param":"rules.typography"}`。超限时直接读取 `fullReportPath` 指向的完整 JSON。文件在运行 CLI 或 MCP 的主机上，可能包含原文，按稿件的保密要求处理。

## 按任务选入口

- **草稿或 Markdown 起稿**　将标题、段落、公式和表格映射成 `verse.compose` 的 `blocks`，行内公式用 `runs`。有摘要、图题、目录和文献时按 `apps/docx-agent/examples/thesis-plan.json` 提交 `verse.thesisPlan`。只采纳用户提供的内容。下方命令可直接预演混排样例。
- **套用参考稿**　先用 `verse.extractStyleProfile` 导出命名样本和空白母版，再用 `verse.profileToRules` 固定规则，在母版新副本中按样本名建稿。见[写入配方](references/repair-workflow.md)。
- **改现有稿**　记下 `verse.overview` 的 `version`。用 `verse.find`、`verse.paragraphs`、`verse.tables`、`verse.sections` 定位目标。按[写入配方](references/repair-workflow.md)处理三线表、公式、图片和跨步骤引用。提交 `edit` 前核对影响范围，预演时省略 `output`。保存后重开复查目标、相邻内容和 `saveDifferences`。
- **验收**　编辑前按[规则速查卡](references/acceptance-rules.md)固定条件，针对同一文件版本执行。只有 `result.ok === true`、`failed` 和 `unknown` 为零或不存在、`missingRules` 为空、`stageMissing` 未置位且人工项均有确认记录时才报告通过。其余情况列出未决项、版本和证据路径。

```powershell
node $cli edit --new "@$VERSE_ROOT\apps\docx-agent\examples\compose.json"
```

多人实时协作读[协作与恢复](references/live-collab.md)。多来源规范、分阶段送审和盲审读[送审](references/submission.md)。维护工具时按 `apps/docx-agent/README.md` 准备样本并运行受影响的测试，用真实稿副本复核。
