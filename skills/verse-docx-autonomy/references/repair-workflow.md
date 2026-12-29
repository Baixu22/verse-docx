# 写入配方

## 选择计划

- 普通草稿按 `apps/docx-agent/examples/compose.json` 准备 `edit`。把 Markdown 标题映射为 `heading` 和 `level`，普通段落用 `paragraph`，行内数学拆成 `runs`，整行数学用 `equation`。LaTeX 去掉外层定界符。整组 `blocks` 只占一个写入步骤。
- 学位论文用 `verse.thesisPlan`。返回的 `before`、`steps` 和 `after` 原样保留，本地把 `savedAfter` 追加到 `after`。连续的长稿内容会合并为 `verse.compose`，图片和目录仍有独立步骤。单批上限 100 步。新文件版本填 `"new"`，母版和已有稿使用读取到的版本。
- 修改已有稿时，专项 `paragraphRepairPlan/mediaRepairPlan/captionRepairPlan/tocRepairPlan/listRepairPlan/sectionRepairPlan` 均带 `verse.` 前缀，把输出步骤放进 `edit.steps`。只有通用 `verse.repairPlan` 的输入放进 `edit.plan`。列表、节和共享样式用 `verse.editImpact` 核对影响对象，授权范围覆盖全部对象后才把同版本、同计划的 `confirmation` 传给 `confirmImpact`。

## 跨步骤引用

`bind` 的键是本步 `args` 的一级参数名，值从 0 起引用先前回执。绑定的键不要再放进 `args`。下列数组可直接放进 `edit.steps`。

```json
[
  {"op":"create.table","args":{"rows":2,"columns":2}},
  {"op":"tables.setCellText","bind":{"nodeId":"0.table.nodeId"},"args":{"rowIndex":0,"columnIndex":0,"text":"通项"}},
  {"op":"tables.setCellContent","bind":{"nodeId":"0.table.nodeId"},"args":{"rowIndex":1,"columnIndex":0,"runs":[{"text":"值"},{"latex":"a_n"},{"text":"2","script":"superscript"}]}},
  {"op":"tables.setCellText","bind":{"nodeId":"2.table.nodeId"},"args":{"rowIndex":1,"columnIndex":1,"text":"保留"}}
]
```

```json
[
  {"op":"create.paragraph","args":{"text":"由定义可得"}},
  {"op":"verse.insertEquation","bind":{"target":"0.paragraph"},"args":{"placement":"after","latex":"\\sum_{i=1}^n i","number":"1-1","alignment":"center","firstLine":0,"spacing":{"line":360,"lineRule":"auto"}}}
]
```

`verse.insertEquation` 只绑定 `target`，取自 `create.paragraph` 的 `i.paragraph` 或 `create.heading` 的 `i.heading`。`tables.setCellContent` 只绑定 `nodeId`。这两项不接受 `anchor`。`verse.compose` 和带格式样本的创建步骤预先给定位置，不接收 `bind/anchor`。`verse.acceptance` 条件在编辑前固定。

## 公式、表格和引文

- 独立公式默认居中、首行缩进 0、行距继承段落样式。可给 `styleId`、`firstLine` 和 `spacing`。`number:"1-1"` 写成静态“（1-1）”。指定已有块用 `target` 和 `placement`。行内用 `inline:{"blockId":"<blockId>","offset":0}`，省略编号和段落参数。
- `latex` 用 Temml 解析，支持函数、省略号、求和、矩阵、分段、对齐和文字。Windows 优先使用 Office 的 `MML2OMML.XSL`，未发现时用 JavaScript 转换。也可改用单个受限 `omml`。批量新增按文稿顺序列 `equation` 块。替换已有独立公式时，在旧段前插入新段，仅对已确认整段可替换的旧段执行 `blocks.delete`，复查前后段、公式计数、编号和对齐。
- 三线表用 `{"kind":"table","threeLine":true,"cells":[["名称","值"],["通项",{"runs":[{"latex":"a_n"}]}]]}`。顶底线 1.5 磅，栏目线 0.75 磅，无竖线，默认重复首行。已有表先读 `verse.tables` 确认内容与地址，再用 `tables.applyThreeLine` 原位修复。跨行表头或缺少可写地址时先核对表结构。
- 既有简单矩形表用 `tables.setCellContent` **替换整格**，支持 `bold/italic`、`script:"superscript"` 或 `"subscript"` 和公式。文件模式会先校验表副本再换表，后续使用最近回执的 `table.nodeId`。
- `superscriptCitations:true` 把正文数字引文自动设为上标，支持全角括号、跨文字片段的引文和带连接号的范围（如 [1]–[2]）。同一批次内遇到参考文献标题后停止处理。数学区间或书目段在 `verse.compose` 的段落上显式设 `superscriptCitations:false`。

## 修复已有三线表

```json
{
  "version":"<sha256>",
  "steps":[{"op":"tables.applyThreeLine","args":{"target":{"tableOrdinal":0},"outerPt":1.5,"headerPt":0.75,"fontSizePt":10.5}}],
  "after":[{"op":"verse.acceptance","args":{"rules":[
    {"id":"border","kind":"tableBorders","args":{"tableOrdinal":0,"topPt":1.5,"bottomPt":1.5,"headerPt":0.75,"fontSizePt":10.5}},
    {"id":"shade","kind":"tableShading","args":{"tableOrdinal":0}},
    {"id":"rows","kind":"tableStructure","args":{"items":[{"tableOrdinal":0,"repeatHeaderRows":[0]}]}}
  ]},"path":"ok","expect":true}]
}
```

表序号在批次开始时解析。另可传 `{"kind":"block","nodeType":"table","nodeId":"<tableNodeId>"}`。按需补行列数和关键格原文。操作保留表内容，清掉冲突格线和直设底纹，写入粗细线，默认 `repeatHeader:true`。统一字号仅用于可定位的纯文字段，复杂行内对象保留原字号时省略 `fontSizePt`。单独清某格用 `{"op":"tables.clearShading","onNoop":"skip","args":{"target":{"tableOrdinal":0,"row":0,"column":1}}}`。跳过的步骤保留序号，无回执可绑定。

## 按标题拆稿和迁移

标题须为唯一正文大纲标题，必要时指定 `level`。选区包含该标题和下级内容，止于下一个同级或更高级标题之前，外层表整体随区间处理。

1. 先读 `verse.overview` 和相邻标题。本地用以下 `read` 请求独占创建附录，保留原包关系、有效节设置和继承的页眉页脚。`start:1` 给导出件首节重启页码。换新路径再传 `part:"remainder"` 可导出其余正文。新文件重开查标题、表、节、页码。导出件沿用源包的附属部件，匿名提交前还需盲审。

```json
{"op":"sections.splitDocument","args":{"heading":"附录","level":1,"part":"section","start":1,"version":"<sha256>","output":"<附录绝对路径.docx>"}}
```

2. 迁入另一稿的章节时，在目标稿的 `steps` 加入下列步骤。支持段落、表格、图片、图表及关联工作簿、样式、编号、脚尾注、书签、域、修订和批注线程。源哈希填导出件的 `result.sha256`，目标版本用目标稿的 `version`。目标位置须为顶层段落、标题或表格。片段沿用目标稿的节设置和主题，重名样式、书签及其他标识会重映射，内部引用随之更新。MCP、`runFile` 和绑定句柄用 `source.data` 传 Base64，拆分结果也以内联 `data` 返回。

```json
{"op":"blocks.copySection","args":{"heading":"附录","source":{"path":"<附录绝对路径.docx>","sha256":"<附录sha256>"},"placement":"before","target":{"kind":"block","nodeType":"heading","nodeId":"<目标标题ID>"}}}
```

迁入前校验包关系、域和书签配对。跨出选区的书签范围、批注范围或不完整修订范围会报 `INCOMPLETE_FRAGMENT`，缺失附件报 `INCOMPLETE_PACKAGE`。引用选区外书签时，目标稿须存在唯一同名书签。绑定自定义 XML 数据的内容控件会报 `UNSUPPORTED_FRAGMENT`。迁入后重读块地址，复查文字、表、图片和引用，再保存重开验收。共享文档的快照与替换接口见[协作与恢复](live-collab.md)。

3. 迁入件验收后，源稿如需删除此节，用 `{"op":"blocks.deleteSection","args":{"heading":"附录","level":1}}`。该操作按块倒序删除并核对剩余块顺序。原生 `blocks.deleteRange` 跨表可能失败。用 `after` 断言被移除的特征文字计数为 0，复查相邻标题、目录和节编号。

## 从参考 DOCX 提取、固定并复用格式

以下请求分别存为工作目录中的 JSON。把示例路径、样本文字和新稿标题换成实际值。输出文件须为新路径。

1. 对参考稿执行 `read`。同名段落补 `nodeId` 或从 0 起的 `occurrence`，`runIndex` 选非空文字片段。

```json
{"op":"verse.extractStyleProfile","args":{"samples":{"heading":{"text":"1 引言"},"table":{"tableOrdinal":0}},"profilePath":"<工作目录绝对路径>/profile.json","templatePath":"<工作目录绝对路径>/blank.docx"}}
```

样本保留段落、文字、表的直接格式和已解析属性。母版保留样式、主题和末节引用的页眉页脚，移除原正文。页眉页脚可能含原署名。多节的设置会记录在 profile，空白母版仅采用末节。

2. 用 `read --new` 离线生成只写一次的规则文件，记录参考文件的 `sourceSha256`。默认生成文字样本的排版和各节页边距，表格样本不自动生成排版规则。新稿使用上一步生成的单节母版时，加上 `sectionMode:"template"`，将参考稿末节的页边距应用于新稿第 0 节。可用 `targets` 指定新稿文本、样式或段落 ID。

```json
{"op":"verse.profileToRules","args":{"profilePath":"<工作目录绝对路径>/profile.json","rulesPath":"<工作目录绝对路径>/rules.json","sectionMode":"template","includeKinds":["typography","sectionGeometry"],"targets":{"heading":{"text":"1 研究背景"}}}}
```

3. 读取 `blank.docx` 的 `verse.overview`，把版本填入 `edit`。也可在 `verse.thesisPlan.args` 提供 `profilePath`。`formatProfile` 可用样本名或直接传 `pPr/rPr/tblPr` 格式 XML。显式 `styleId` 优先。批量写入时放在每个块上。

```json
{"version":"<sha256>","profilePath":"<工作目录绝对路径>/profile.json","steps":[{"op":"create.heading","args":{"level":1,"text":"1 研究背景","formatProfile":"heading"}}],"after":[{"op":"verse.acceptance","args":{"rulesPath":"<工作目录绝对路径>/rules.json"},"path":"ok","expect":true}]}
```

## 本地路径和 INLINE_ONLY

只有本地 CLI 会读取图片 `src` 的 PNG、JPEG、GIF 绝对路径和 `templates.apply.source` 的 DOCX 绝对路径。MCP、`runFile` 与绑定会话使用内联内容，传路径会触发 `INLINE_ONLY`。格式样本与规则也需以内联对象提供。

```powershell
$src = 'data:image/png;base64,' + [Convert]::ToBase64String([IO.File]::ReadAllBytes("$work\图.png"))
$source = @{kind='base64'; filename='模板.docx'; data=[Convert]::ToBase64String([IO.File]::ReadAllBytes("$work\模板.docx"))}
```

## 复查和目录

`edit` 预演核对 `changes/saveDifferences`，再填 `output` 保存。文本锚点只能指向输入版本里不重叠的原文。段落修复每批后从 `offset:0` 重读，传上轮 `signature` 为 `previousSignature`。遇 `NO_PROGRESS` 时核查原因，最后重扫剩余步骤。

`verse.insertToc` 按 `beforeHeading` 和 `depth` 建目录。简单域先在导出件执行 `verse.tocRepairPlan` 的 `mode:"all"`，重建目录与页码链接。标准复合目录用 `"finalize":{"tocPageNumbers":true}` 单独更新 PAGEREF 缓存。已有静态超链接目录可用相同参数刷新。默认 Word，默认最多 3 轮，`maxPasses` 取 1 至 20，包含最终复测。

复杂域、含修订的旧目录或隐藏制表符可用下列文件 `edit` 请求重建为静态超链接。先确认唯一目录标题和紧随旧目录的正文标题，`beforeHeading` 作为边界校验。从全文大纲取标题，包含目录前的摘要等标题。若只收录目录后的章节，设 `includeBeforeTitle:false`。条目按级别缩进，每条创建书签链接、可见制表符、点前导右对齐和页码。默认按目录节版心宽定位，可用 `tabPosition:8300` 指定 twip。静态目录随改稿再次回填，增删标题时重新生成。

```json
{
  "version":"<sha256>",
  "finalize":{"tocPageNumbers":true,"engine":"libreoffice","maxPasses":6,"rebuild":{"title":"目录","beforeHeading":"引言","maxLevel":3}},
  "after":[{"op":"verse.acceptance","args":{"engine":"libreoffice","rules":[{"id":"toc","kind":"toc","args":{"minEntries":1,"verifyPageTargets":true}}]},"path":"ok","expect":true}]
}
```

`minEntries` 按预期条数填写。检查 `finalization.tocPageNumbers` 的 `passes`、`updated`、`entryCount`、PDF 指纹及 `sourceSha256`。目标重复、页码证据不足或未收敛时不发布。引擎和外部 PDF 见[规则速查卡](acceptance-rules.md)。

## 多轮会话

`node $cli session $inputDoc` 保持一个打开的副本。每行输入一个 JSON，逐行读取响应。通过 `read` 取得当前 `version`，每次 `edit` 和 `save` 都用上次确认的修订号。以下每行按上一步结果替换占位符后再发。

```jsonl
{"tool":"read","request":{"op":"verse.overview"}}
{"tool":"edit","request":{"version":"<revision>","steps":[{"op":"tables.applyThreeLine","args":{"target":{"tableOrdinal":0}}}],"after":[{"op":"verse.tables","path":"total","compare":"gte","expect":1}]}}
{"tool":"save","request":{"version":"<revision>","output":"<新文件绝对路径.docx>","after":[{"op":"verse.acceptance","args":{"rules":[{"id":"b","kind":"tableBorders","args":{"tableOrdinal":0}}]},"path":"ok","expect":true}]}}
```

会话也支持 `catalog` 和 `audit`。请求内容用内联值。只有 `save` 导出、重开验收并发布，可带 `finalize`，回填只作用于导出件。会话继续使用修订号，另行打开保存件用 `sha256`。失败时检查 `applied`、`lastVerifiedRevision` 和当前内容，再确定剩余步骤。结束输入会丢弃未保存的改动。
