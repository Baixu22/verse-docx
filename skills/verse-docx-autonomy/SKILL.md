---
name: verse-docx-autonomy
description: 使用 Verse DOCX Agent 在本地文件或实时协作文档中建稿、编辑、修复和验收 Word 论文。适用于按学校和送审阶段检查格式、目录页码、公式、引文、盲审信息以及需要 Word 精确分页或 SDK 原生操作的任务。
metadata:
  short-description: 论文建稿、协作修复和 Word 逐项验收
---

# Verse DOCX 自主操作

从含有 `apps/docx-agent/cli.mjs` 的仓库根目录执行。已安装的技能只提供说明，代码与样例在仓库中。缺依赖时用 `pnpm install --frozen-lockfile --filter @verse/docx-agent`。Node 入口为 `apps/docx-agent/src/index.mjs`。保留用户原稿，用新路径交付。

## 选择流程

- **新建论文**：按 `apps/docx-agent/examples/thesis-plan.json` 准备调用方给出的题名、摘要、关键词、章节、图表、公式和文献，不编造材料。用 `verse.thesisPlan` 或 `compileThesisPlan(args)` 取得计划；核对层级、空白前置条件、占位和总步数。按[写入流程](references/repair-workflow.md)执行。运行 `node apps/docx-agent/examples/build-thesis.mjs` 预演合成稿；加未占用的输出路径才会执行 Word 终检并保存样例。
- **已有稿**：读取版本后定位目标，优先沿用已观察到的样式、编号、节与锚点；用专项计划修改，不套用空白起稿计划。只有目标或要求无法从材料推断时才询问。
- **协作**：用宿主的 `bindDocument` 绑定当前句柄，照常走 SDK 写入、同步与结构复查，不因协作跳过操作。让宿主从已确认修订导出副本，另记文件哈希，完成保存态和 Word 检查。修订变化后重新取证，不以旧副本代表新修订。
- **送审**：按[规则说明](references/acceptance-rules.md)核对学校、专业、规范版本、条款与阶段。示例不是正式要求，不推定字体、标题名、纸张或固定模板。

## 先取证再修改

```powershell
'{"op":"verse.overview"}' | node apps/docx-agent/cli.mjs read input.docx -
'{"op":"verse.acceptance","param":"rules.tableStructure"}' | node apps/docx-agent/cli.mjs catalog input.docx -
```

1. 保留返回的 `version`。从 `verse.overview` 开始；用 `verse.content`、`verse.paragraphs`、`verse.tables` 取得块 ID、完整段落、表格坐标和单元格覆盖情况。按需展开，优先使用结构化证据而非截图或 XML 转储。
2. 用 `verse.lists` 核对列表序列、层级和标记；用 `verse.sections` 检查页边距、分栏、页眉页脚与节范围。域、题注、引用和链接按需读取 `verse.fields`、`verse.captions`、`verse.references`、`verse.crossReferences`、`verse.toc`、`verse.media` 和 `verse.relations`。
3. 使用 `catalog` 核对当前参数和能力。修复前确认共享影响；以版本、前置条件、写入步骤和后置条件执行 `edit`。文件先不带 `output` 预演，保存后重开，核对目标、未授权相邻内容和保存差异。失败时检查已完成前缀，禁止仅更换版本号重放。
4. 按同一版本逐条报告 `passed/failed/unknown`、冲突、必检缺项、建议项、扫描缺口和人工项。只有证据齐全且满足条件才能判通过。命令成功、保存成功和 `automatedOk` 都不等于可提交。给出产物、版本、证据路径及未决事项，不泄露盲审身份原文。

## 回归

修改本工具或技能后，按仓库 `apps/docx-agent/README.md` 准备合成样例，运行受影响测试。有实际稿件时在副本上验证，保留结果摘要、技能来源和报告的绝对路径。

```powershell
node --check apps/docx-agent/src/contracts.mjs
node --check apps/docx-agent/src/views.mjs
pnpm --filter @verse/docx-agent test
$codexRoot = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $HOME '.codex' }
python -X utf8 -B (Join-Path $codexRoot 'skills/.system/skill-creator/scripts/quick_validate.py') skills/verse-docx-autonomy
```
