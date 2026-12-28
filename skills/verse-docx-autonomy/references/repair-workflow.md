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

- 独立公式默认居中、首行缩进 0、行距继承段落样式。可给 `styleId`、`firstLine` 和 `spacing`。`number:"1-1"` 写成静态“（1-1）”。指定已有块用 `target` 和 `placement`。行内用 `inline:{"blockId":"段落ID","offset":0}`，省略编号和段落参数。
- `latex` 用 Temml 解析，支持函数、省略号、求和、矩阵、分段、对齐和文字。Windows 优先使用 Office 的 `MML2OMML.XSL`，未发现时用 JavaScript 转换。也可改用单个受限 `omml`。批量新增按文稿顺序列 `equation` 块。替换已有独立公式时，在旧段前插入新段，仅对已确认整段可替换的旧段执行 `blocks.delete`，复查前后段、公式计数、编号和对齐。
- 三线表用 `{"kind":"table","threeLine":true,"cells":[["名称","值"],["通项",{"runs":[{"latex":"a_n"}]}]]}`。顶底线 1.5 磅，栏目线 0.75 磅，无竖线，默认重复首行。已有普通矩形表先用 `verse.tables` 核对每格文本。若可完整重建，用 `verse.compose` 的 `target:{"kind":"block","nodeType":"table","nodeId":"旧表ID"}` 和 `placement:"before"` 插入新表，在候选副本核对行列、值、表头及位置后再按原 ID 删除旧表。合并、域、批注、嵌入对象等需单独保留。
- 既有简单矩形表用 `tables.setCellContent` **替换整格**，支持 `bold/italic`、`script:"superscript"` 或 `"subscript"` 和公式。文件模式会先校验表副本再换表，后续使用最近回执的 `table.nodeId`。
- `superscriptCitations:true` 把正文数字引文自动设为上标，支持全角括号、跨文字片段的引文和带连接号的范围（如 [1]–[2]）。同一批次内遇到参考文献标题后停止处理。数学区间或书目段在 `verse.compose` 的段落上显式设 `superscriptCitations:false`。

## 从参考 DOCX 提取、固定并复用格式

以下请求分别存为工作目录中的 JSON。把示例路径、样本文字和新稿标题换成实际值。输出文件须为新路径。

1. 对参考稿执行 `read`。同名段落补 `nodeId` 或从 0 起的 `occurrence`，`runIndex` 选非空文字片段。

```json
{"op":"verse.extractStyleProfile","args":{"samples":{"heading":{"text":"1 引言"},"table":{"tableOrdinal":0}},"profilePath":"D:/论文/profile.json","templatePath":"D:/论文/blank.docx"}}
```

样本保留段落、文字、表的直接格式和已解析属性。母版保留样式、主题和末节引用的页眉页脚，移除原正文。页眉页脚可能含原署名。多节的设置会记录在 profile，空白母版仅采用末节。

2. 用 `read --new` 离线生成只写一次的规则文件，记录参考文件的 `sourceSha256`。默认生成文字样本的排版和各节页边距，表格样本不自动生成排版规则。新稿使用上一步生成的单节母版时，加上 `sectionMode:"template"`，将参考稿末节的页边距应用于新稿第 0 节。可用 `targets` 指定新稿文本、样式或段落 ID。

```json
{"op":"verse.profileToRules","args":{"profilePath":"D:/论文/profile.json","rulesPath":"D:/论文/rules.json","sectionMode":"template","includeKinds":["typography","sectionGeometry"],"targets":{"heading":{"text":"1 研究背景"}}}}
```

3. 读取 `blank.docx` 的 `verse.overview`，把版本填入 `edit`。也可在 `verse.thesisPlan.args` 提供 `profilePath`。`formatProfile` 可用样本名或直接传 `pPr/rPr/tblPr` 格式 XML。显式 `styleId` 优先。批量写入时放在每个块上。

```json
{"version":"母版版本","profilePath":"D:/论文/profile.json","steps":[{"op":"create.heading","args":{"level":1,"text":"1 研究背景","formatProfile":"heading"}}],"after":[{"op":"verse.acceptance","args":{"rulesPath":"D:/论文/rules.json"},"path":"ok","expect":true}]}
```

## 本地路径和 INLINE_ONLY

只有本地 CLI 会读取图片 `src` 的 PNG、JPEG、GIF 绝对路径和 `templates.apply.source` 的 DOCX 绝对路径。MCP、`runFile` 与绑定会话使用内联内容，传路径会触发 `INLINE_ONLY`。格式样本与规则也需以内联对象提供。

```powershell
$src = 'data:image/png;base64,' + [Convert]::ToBase64String([IO.File]::ReadAllBytes("$work\图.png"))
$source = @{kind='base64'; filename='模板.docx'; data=[Convert]::ToBase64String([IO.File]::ReadAllBytes("$work\模板.docx"))}
```

## 复查和目录

`edit` 预演核对 `changes/saveDifferences`，再填 `output` 保存。文本锚点只能指向输入版本里不重叠的原文。段落修复每批后从 `offset:0` 重读，传上轮 `signature` 为 `previousSignature`。遇 `NO_PROGRESS` 时核查原因，最后重扫剩余步骤。

`verse.insertToc` 按 `beforeHeading` 和 `depth` 建目录。简单域先在导出件执行 `verse.tocRepairPlan` 的 `mode:"all"`，重建目录与页码链接。完整目录可用 `edit.finalize:{"tocPageNumbers":true}` 单独更新页码，配固定 `after` 和 `toc.verifyPageTargets:true`。最多三轮 Word 排版。检查 `finalization.tocPageNumbers` 的轮数、目标数、PDF 指纹及 `sourceSha256`。
