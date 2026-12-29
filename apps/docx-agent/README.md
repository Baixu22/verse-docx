# Verse DOCX Agent

这套工具让 Agent 先定位文档中的对象，再用 SuperDoc SDK 读取、编辑和验收。规则来自调用方提供的目标、文档中的样式和实际内容。工具本身没有固定模板、字体、页边距或章节名称。

## 快速开始

从任意目录用仓库绝对路径启动。下文的相对路径示例以仓库根目录为基准。UTF-8 JSON 可从标准输入 `-` 或 `@绝对路径` 读取。PowerShell 管道先设 `$OutputEncoding = [Text.UTF8Encoding]::new($false)`。每次新建请求、输出和验证文件都可放在仓库外。

```powershell
$VERSE_ROOT = 'C:\Users\27933\Desktop\versedocx'
$cli = Join-Path $VERSE_ROOT 'apps\docx-agent\cli.mjs'
node $cli edit --new "@$VERSE_ROOT\apps\docx-agent\examples\compose.json"
```

[混排样例](examples/compose.json) 在一个 `verse.compose` 步骤里生成标题、行内与独立原生公式、三线表、表内公式和上标数字引文。保存后重开，检查公式数量、表头和正文引文。详见[写入配方](../../skills/verse-docx-autonomy/references/repair-workflow.md)和[规则速查卡](../../skills/verse-docx-autonomy/references/acceptance-rules.md)。

使用仓库的 Node.js 和 pnpm 环境。首次安装依赖可运行 `pnpm install --frozen-lockfile --filter @verse/docx-agent`。本包使用已发布的 `@superdoc/sdk@2.26.0`，可独立于前端开发服务器运行。

```powershell
node apps/docx-agent/cli.mjs --help
node apps/docx-agent/cli.mjs schema edit
node apps/docx-agent/cli.mjs edit --new '@apps/docx-agent/examples/new.json'
```

[新建文档示例](examples/new.json) 生成标题、段落和表格，再填写四个单元格。最后检查标题、数量列和正文。省略 `output` 时会在临时目录完成保存和重开验收，返回 `status: "preview"`。要保留文件，可在请求顶层加入 `"output": "材料清单.docx"`。

现有文件可以从一次小范围查询开始。以下 PowerShell 示例使用仓库内的样式继承样本。

```powershell
$cli = 'apps/docx-agent/cli.mjs'
$file = 'apps/docs/public/fixtures/word-compatibility/3-08-style-inheritance.docx'
node $cli catalog $file
'{"search":"tables","mode":"write","limit":3}' | node $cli catalog $file -
'{"op":"verse.overview"}' | node $cli read $file -
'{"op":"verse.find","args":{"text":"I am Child Style"}}' | node $cli read $file -
```

每条命令只输出一份 JSON 结果。也可用 `pnpm docx` 代替 `node apps/docx-agent/cli.mjs`。请求可以用 JSON 参数、`@文件路径` 或标准输入 `-` 传入。Windows PowerShell 5.1 写入非 ASCII 内容时，建议使用 UTF-8 请求文件。退出码 0 为执行成功，1 为请求或编辑失败，2 为独立验收存在失败或证据不足。

## 从空白起稿到交付副本

在仓库根目录运行。样例全部为虚构材料，展示操作流程，不代表学校标准。第一条只预演建稿和重开检查；第二条还需要 Windows 桌面版 Word，会精确分页并把通过自动检查的副本保存到未占用的新路径。

```powershell
node apps/docx-agent/examples/build-thesis.mjs
node apps/docx-agent/examples/build-thesis.mjs '组合稿.docx'
node apps/docx-agent/cli.mjs read '组合稿.docx' '@apps/docx-agent/examples/submission.json' --full
```

1. 按[建稿请求](examples/thesis-plan.json)提供题名、摘要、关键词和从一级开始的章节。正文支持 `text` 或 `runs`，表格每行列数相同，可混用字符串与 `{"runs":[{"latex":"a_n"}]}`。图片提供来源和替代文字。`verse.thesisPlan` 把长稿及含格式样本的连续内容合并成 `verse.compose`，图片和目录单独处理。空值、未填占位、跳级和合并后仍超过 100 步的计划会报错。
2. 用 `verse.thesisPlan` 或 Node 的 `compileThesisPlan(args)` 生成 `before/steps/after/savedAfter`。计划不是写入；保留空白前置条件，已有稿用专项修复。文件编辑带读取的版本（新建为 `new`），将 `savedAfter` 追加到 `after`，示例见[构建脚本](examples/build-thesis.mjs)。不传 `output` 只预演；发布前重开、核对版本与后置条件，失败不覆盖原件或已有输出。
3. 实时协作在绑定句柄执行同一组 `before/steps/after`。先核实双方修订和内容，再由宿主导出该修订；以导出件的文件哈希重新读取和核验 `after + savedAfter`。对 SDK 不能直接建立复合目录的上下文，`verse.insertToc` 在首节标题前写入可见的 Word 简单目录域。该域的标题缓存不是页码证据；在导出件上用 `verse.tocRepairPlan` 的 `mode: "all"` 步骤重建链接，再终检。副本终检不会替换共享文档。
4. 给文件 `edit` 传 `finalize: {tocPageNumbers: true}`。已有完整目录只修页码时可省略 `steps`，但仍须给出 `version` 和 `after`。标准域更新 PAGEREF 缓存，静态目录更新超链接行尾数字。加 `rebuild:{title:"目录",beforeHeading:"引言"}` 从大纲重建可见点前导目录。`engine` 可选 `word` 或 `libreoffice`，`maxPasses` 默认 3，范围 1 至 20。逐轮复验目标标题、实际页码和文件指纹，证据不足或不收敛时不发布。核对 `finalization.tocPageNumbers` 的 `passes/updated/entryCount/pdf` 和最终版本。

### 公式、引文与送审判断

- `{"op":"verse.insertEquation","args":{"latex":"x_i^2","number":"1-1"},"bind":{"target":"0.paragraph"}}` 将可编辑公式写到第 0 步新建段落之后。独立段默认居中、首行缩进 0，行距继承样式，编号为静态文本。行内改传 `inline:{blockId,offset}`，省略 `target` 和段落设置。Temml 解析不带定界符的 LaTeX，Windows 优先用 Office 16 安装目录下的 `MML2OMML.XSL`，未发现时用 `mathml2omml`。也可提供单个受限 `m:oMath`。重开用 `equations` 核验。
- `threeLine:true` 使用 1.5 磅顶线和底线、0.75 磅栏目线，默认重复首行。`tables.setCellContent` 支持普通矩形表整格混排，文件模式下校验副本后换表，下一步从最近一次写入回执绑定 `i.table.nodeId`。协作中批量写入与单段单元格保留可编辑内容控件，见[协作说明](../../skills/verse-docx-autonomy/references/live-collab.md)。
- `verse.extractStyleProfile` 导出段落和表格样本、样式、节及页眉页脚关系。本地 CLI 可用 `templatePath` 生成采用末节设置的空白母版。`verse.profileToRules` 离线生成带来源哈希的固定规则，新文件独占创建。按母版建单节新稿时传入 `sectionMode:"template"`，将末节页边距映射到新稿第 0 节。默认按原节号生成全部页边距规则。通过 `edit.profilePath` 或 `verse.thesisPlan.args.profilePath` 加载样本，用 `formatProfile` 引用名称或直接传格式属性。母版可能保留原页眉页脚文字。
- `citationCoverage` 默认要求每条书目都被引用，识别带编号的“参考文献”。用 `headingPattern` 自定义标题，`excludePatterns` 排除数学区间，`requireSuperscript:true` 在保存包检查数字文本引文上标。`sourceEntries` 可核对给定书目，来源真实性另核。
- `paginationLayout` 检查实际跨页和分节起止页；`repeatHeaderWhenSplit` 交叉核对 Word 与文档包的表头配置，不能证明每页视觉效果。续表题名、图片文字和附件需人工复核。
- 按[阶段清单](examples/submission.json)替换规范与材料。用 `verse.submissionCheck` 区分 `requiredRules`、建议项与 `manualChecks`。阶段遗漏、必检缺失、来源冲突、必检失败或未知均不能通过自动检查。盲审用 `blindReview.identities` 提供已知身份线索并检查占位和扫描缺口。示例署名稿的 `automatedOk: true` 只表示自动检查通过；仍有人工项时 `ok: false`，不能据此宣称已可提交。

## Agent 的四个入口

| CLI | MCP | 建议调用时机 |
| --- | --- | --- |
| `catalog` | `docx_catalog` | 先按读写类别和名称检索，选好操作再获取参数与字段约束 |
| `read` | `docx_read` | 读概览、定位文本、查看格式来源、提取指定对象或字段 |
| `audit` | `docx_audit` | 在同一文档版本下批量比较值，默认只返回异常项 |
| `edit` | `docx_edit` | 执行有顺序的操作，检查修改结果，文件模式可预演或另存 |

不传 `search` 时，`operations` 按 `read/write` 列出当前可用名称。若按前缀压缩，按 `operationFormat` 拼接前缀与每个后缀。用 `{"op":"format.apply","path":"parameters.properties.inline"}` 只查行内参数。`catalog --new` 查指定操作时跳过打开文档，`{"ops":["tables.setBorders","tables.clearShading"],"path":"parameters.required"}` 同时查询多个操作，共用定位结构在 `$defs`。也可用 `{"op":"format.apply","param":"inline","path":"parameter.schema.properties.fontSize"}` 查单项。支持格式样本的创建操作另给 `withFormatProfile`。本地 CLI 可直接传入图片 `src` 和模板 `source` 的绝对路径。MCP、`runFile` 和绑定会话使用内联 `data:image/` 或模板 `base64`。

读操作支持 `path` 和 `pick`。例如以下请求只提取表格 ID 和顺序。

```json
{
  "op": "blocks.list",
  "args": { "nodeTypes": ["table"] },
  "path": "blocks",
  "pick": ["nodeId", "ordinal"]
}
```

路径使用点号分层，数字从 0 开始，`*` 遍历数组。分页视图默认返回 10 项，最多 100 项，`next` 是下一次的 `args.offset`。超过 8,000 个字符时，CLI 和 MCP 把完整响应写到运行主机的独立临时目录，返回结构化摘要和 `fullReportPath`。文件可能含原稿，按保密要求清理。落盘失败时检查 `reportError`。CLI 的 `--full` 只取消传输预算。

## 按问题取得证据

| 视图 | 输入 | 返回信息 |
| --- | --- | --- |
| `verse.overview` | 可选分页 | 文档计数和大纲，长文先读这一项 |
| `verse.find` | `text`，可选 `blockId`、`regex`、`context`、`runs` | 区分大小写的命中、段落 ID、起止位置和短上下文。单段命中附可复用的 `anchor` |
| `verse.paragraph` | `blockId` | 正文或表格内段落的直接属性、SDK 解析值、引用样式属性和段落默认值 |
| `verse.format` | 文本锚点，可选 `keys` | 选区的直接格式和生效格式，保留混合值、空值等状态 |
| `verse.style` | `id`，可选 `type` | 段落、字符或表格样式的定义、继承链、字体槽位和属性来源 |
| `verse.profile` | 可选 `styleId`、`blockId`、`keys` | 按段落样式和生效格式组合汇总文字片段，列出次数、样例位置和缺项 |
| `verse.ranges` | 同上，可加 `where`、`anchors` | 逐个列出符合条件的区间，包含段落 ID、起止位置、格式值和来源。默认省略正文 |
| `verse.table` | `nodeId`，可选 `row`、`column` | 单元格起始行列、跨行跨列、段落 ID 和纯文本。嵌套表格按 SDK 提供的段落顺序展开，多段单元格附 `blockIds` |
| `verse.references` | 可选分页 | REF、PAGEREF 和 NOTEREF 对应的书签、字段摘要值和原始缓存值 |
| `verse.layout` | 可选 `includeBlocks` 和分页 | 章节页面尺寸、边距、栏数、可用区域、解析后的段落流属性以及估算行数和页数 |
| `verse.relations` | 可选 `kind`、`includeData` 和分页 | 书签、域、交叉引用、题注、目录、引用、图片、超链接和章节关系图，列出未解析和证据不足的边 |
| `verse.repairPlan` | `where`、`keys`、`inline` | 根据调用方给出的生效格式条件生成带文字锚点的 `format.apply` 步骤，不修改文档 |
| `verse.content` | `type`、`tableOrdinal`、`text`、`nonEmpty` | 从 SDK 提取结果中返回稳定块 ID、标题层级和嵌套表格坐标，适合给 RAG 或验收器提供低噪声上下文 |
| `verse.paragraphs` | `text`、`regex`、`styleId`、`type`、`tableOrdinal`、`includeProperties` | 返回段落和标题的文本、样式、表格坐标、直接属性、生效属性、样式属性和文档默认值，适合做精确的段落规则匹配 |
| `verse.tables` | `tableOrdinal`、`includeCells` | 枚举逻辑表格，返回行列覆盖、空单元格、文本和父表坐标。可写地址见 `tableNodeId`、`cellNodeId`，嵌套表等未映射的地址返回 `null` |
| `verse.fields` | `fieldType`、`story`、`target`、`requireTarget` | 统一返回域类型、指令、缓存结果、目标书签、完整性和目标解析状态，减少 Agent 解析原始域 XML 的需要 |
| `verse.media` | `exact`、`engine`、`includeData` | 返回图片的 alt 文本、占位 alt、题注、布局、锚定段落和可选精确页码。支持 Word、LibreOffice 和外部 PDF，匹配方式和缩放误差随页级证据返回 |
| `verse.captions` | `label`、`exact` | 返回题注标签、复合编号文本、题注段落、图片候选和可选精确页码。编号保留 `3-1` 这类原始文本 |
| `verse.toc` | `exact`、`includeEntries` | 返回目录配置、目录项、显示页码和可选的正文目标页，避免 Agent 解析目录域的原始指令 |
| `verse.crossReferences` | `types`、`exact` | 返回 REF、PAGEREF 和 NOTEREF 的目标、缓存值、书签解析和可选页码比较 |
| `verse.acceptance` | `rules`、`evidenceMode`、`debug`、`includeEvidence` | 先用完整证据判断，再按选项返回问题与样本、计数或全部行 |
| `verse.paragraphRepairPlan` | `text`、`regex`、`styleId`、`where`、`patch` | 根据段落文本、样式或属性条件生成 `styles.paragraph.*` 和 `format.paragraph.*` SDK 步骤，不修改文档 |
| `verse.mediaRepairPlan` | `exact`、`onlyMissing`、`altFrom`、`descriptions` | 根据题注或调用方提供的描述生成 `images.setAltText` 步骤，返回已跳过图片和生成依据 |
| `verse.captionRepairPlan` | `label`、`text`、`where`、`patch.text` | 根据题注标签或文本生成带原描述和段落锚点的 replace 步骤，保留题注地址和原始编号证据 |
| `verse.tocRepairPlan` | `mode`、`tableOrdinal` | 根据目录清单生成 `toc.update` 步骤，可只更新页码或重建全部目录 |
| `verse.lists` | `listId`、`text`、`kind`、`level`、`includeState` | 返回列表项、序列 ID、标记文本、序号路径、层级和可选 `lists.getState` 编号证据 |
| `verse.sections` | `sectionIndex` | 返回节的页面尺寸、边距、栏配置、段落范围、页眉页脚引用和可用排版区域 |
| `verse.editImpact` | `steps` | 写前核对共享列表、节和样式的影响范围，返回本组步骤的确认值 |
| `verse.listRepairPlan` | `text`、`where`、`patch` | 根据实际列表项生成 `lists.setLevel`、`lists.setType`、`lists.setValue` 步骤，不修改文档 |
| `verse.sectionRepairPlan` | `sectionIndex`、`where`、`patch` | 根据节的实际地址生成 `sections.setPageMargins` 和 `sections.setColumns` 步骤，不修改文档 |

### 真实论文验收规则

规则由调用方提供，工具不内置学校模板。仓库附带开题报告示例 [opening-report.acceptance.json](../../examples/thesis/opening-report.acceptance.json)，覆盖标题和章节、封面表格字段、引用编号、图表题注、几何排版、文档计数、进度表空单元格和日期顺序。

细粒度规则包括 `paragraphFormat`、`tableStructure`、`fieldIntegrity`、`mediaAccessibility`、`citationCoverage`、`listIntegrity` 和 `sectionGeometry`。这些规则只依赖调用方提供的条件，不假设学校的标题名称、字体或版式。`fieldIntegrity` 会检查域是否完整、是否有缓存结果以及交叉引用目标是否存在。`mediaAccessibility` 会区分真实 alt 文本和 Word 默认的 `Picture 1` 占位文本。`citationCoverage` 会对比正文 REF 域与参考文献 SEQ 域的编号集合。`listIntegrity` 检查列表序列、层级路径、标记和指定项。`sectionGeometry` 检查节的有效可用区域、边距和栏配置。

用 `catalog` 查询 `{"op":"verse.acceptance","param":"rules"}` 获取类型索引，再用 `param:"rules.tableLabels"` 等查询各类型参数。每次验收的规则 ID 必须唯一；未知参数、冲突的作用域或非法范围会拒绝请求。封面表号可在 `tableLabels.args.tableOrdinal` 统一指定，也可按标签指定（从 0 起）。段落规则用 `where` 过滤候选，用 `properties` 断言全部候选的格式，避免把不合格段落预先过滤掉。

`requiredText` 默认按块内非重叠出现次数计数；模式项写 `unit:"blocks"` 才按块计。正文抽取不能证明全文匿名，限定正文排除项须显式写 `scope:"extracted"`。`outline` 的 `order:"exact"`（或 `exactOrder:true`）要求完整序列，允许夹入其他标题用 `order:"subsequence"`。`dateOrder` 默认逐行解析中文年月日，表头需用 `startRow` 排除，可用 `endRow` 限定末行（从 0 起，含两端）。节边距和栏间距按英寸比较，只容许半 twip 存储舍入差。缺失属性标记待核，不当作零。

需要把 Word 的真实分页纳入验收时，使用 [opening-report.exact.acceptance.json](../../examples/thesis/opening-report.exact.acceptance.json)。它把精确分页、目录、交叉引用、题注和图片锚点放在同一轮检查中。规则仍由调用方决定，`minPages`、题注前缀、是否要求目录以及图片类型都可以替换。

```powershell
$file = '面向商户经营数据分析的智能报表系统_柏旭_开题报告.docx'
$rules = Get-Content examples/thesis/opening-report.acceptance.json -Raw
$request = @{ op = 'verse.acceptance'; args = ($rules | ConvertFrom-Json) } | ConvertTo-Json -Depth 20
$request | node apps/docx-agent/cli.mjs read $file - --full
```

真实 Word 渲染使用 Microsoft Word COM。下面的脚本会打开输入副本、保留已保存的域和目录缓存、重新分页、导出 PDF，再把段落、页码、域、目录项、题注、图片锚点和 PDF SHA-256 写入同一份验收结果。

```powershell
node examples/thesis/verify-opening-report.mjs `
  '面向商户经营数据分析的智能报表系统_柏旭_开题报告.docx' `
  examples/thesis/opening-report.exact.acceptance.json `
  opening-report.exact.result.json
```

精确证据包括 `engine`、`exact`、`pageCount`、`pdfSha256`、段落映射覆盖率、域缓存值、交叉引用目标、目录页码、题注所在页、图片锚定段落、题注相对位置和节的起止页。目录不存在时，`required: false` 会把它作为可解释的通过结果。最终论文可将其改成 `required: true`。

规则结果适合由 Agent 继续决策。`failed` 表示证据充足且条件不满足，`unknown` 表示规则或宿主没有提供足够证据，`evidence` 保留命中的块、表格单元格、编号缺口和排版估算。

`find`、`format`、`profile` 和 `ranges` 默认检查正文，可通过 `args.in` 传入 SDK 的 story 地址来指定页眉、页脚或注释等范围。`profile` 的 `fontSizePt` 和 `format` 的 `fontSize.value` 均以磅计。中文字体可查 `verse.style` 的 `resolvedRun.fonts.eastAsia`，拉丁字体可查 `ascii` 和 `hAnsi`。两者和最终排版时的字体替代是不同信息。

段落返回的 `resolved` 只包含 SDK 实际解析的属性。查行距、缩进或对齐时可分别检查 `direct`、`resolved`、`styleProperties` 和 `defaults`。引用字段的 `listed` 说明书签清单中是否存在目标，`cached` 是文档中保存的值。核对真实页码仍需排版后的页序证据。

## 排版量化和关系检查

`verse.layout` 返回每个 section 的页面尺寸、方向、边距、栏数、可用宽高和块数量。块级结果包含解析字号、行距、估算行数、估算高度和 `keepWithNext` 等流属性。`estimatedLines` 和 `estimatedPages` 使用当前 DOCX 结构及 SDK 解析值计算，返回中的 `evidence` 和 `estimation` 会标明估算依据。它适合发现异常边距、无效可用区域、内容高度超出 section 以及可能影响分页的流属性。

```json
{
  "op": "verse.layout",
  "args": { "includeBlocks": true, "limit": 50 }
}
```

需要检查文档关系时使用 `verse.relations`。每条边包含来源、目标、关系类型和证据状态。`resolved` 表示目标在当前文档清单中存在，`unresolved` 表示目标明确缺失，`unverified` 表示 SDK 没有提供足够的目标清单。引用源清单为空时，工具保留引用边并标记为 `unverified`，避免把证据缺失误判为引用错误。

```json
{
  "op": "verse.relations",
  "args": { "kind": "field", "includeData": false, "limit": 100 }
}
```

### 旧稿修复、拆分和连续编辑

- `verse.tables` 返回 `tableNodeId` 和 `cells[].cellNodeId`。格内段落在 `blockIds`。以现有表为目标可写 `target:{tableOrdinal:0}`，指定格时补 `row,column`。坐标从 0 起，在批次开始时解析。新建表用回执绑定。
- `tables.applyThreeLine` 处理直接边框、底纹、首行重复和可选的表内文字字号。用 `tableBorders`、`tableShading`、`tableStructure` 查保存包。按大纲拆稿用 `read` 的 `sections.splitDocument`，跨表删节和复制片段用 `blocks.deleteSection`、`blocks.copySection`。详见[写入配方](../../skills/verse-docx-autonomy/references/repair-workflow.md)。
- `blocks.copySection` 迁移所选章节及其图片、图表附件、样式、编号、脚尾注、书签、域、修订和批注线程。目标节设置及主题沿用目标稿。标识冲突会重映射，内部引用同步更新，缺失依赖和不完整范围在替换前报错。文件编辑保存重开验收，共享句柄通过 SDK 替换同步给同伴。
- `edit` 或单步支持 `onNoop:"skip"|"fail"`，单步优先。原生方法末段为 `set*` 时默认跳过修订号未变的 `NO_OP`，其他操作默认失败。回包给出 `skippedNoop`，跳过的步骤不提供绑定值。差异样本由 `details:true` 开启。
- `node $cli session $inputDoc` 每行接收 `{"tool":"read","request":{"op":"verse.overview"}}` 这类请求，共用修订号和副本。显式 `save` 接收 `version,output,after` 及可选 `finalize`，重开验收后发布。EOF 丢弃未导出的改动。文件模式用 SHA-256，会话用修订号。

### 精确分页和对象锚点

`verse.render`、`verse.acceptance`、`verse.submissionCheck` 及启用 `exact:true` 的目录、图片、题注、交叉引用视图在 `args` 选 `engine`。选 `libreoffice` 用独立用户目录转换，选 `pdf` 传 `pdf:{sourceSha256,sha256,data}`，本地 CLI 可用 `path` 代替 Base64 的 `data`。PDF 取证使用 Python 和 PyMuPDF，可设 `VERSE_SOFFICE`、`VERSE_PYTHON`。

LibreOffice 和外部 PDF 提供物理页坐标、换行文本及大纲定位，结合保存包检查目录目标、PAGEREF 页码、图片与图题位置、表格起止页、逐页重复表头和节边界。图片使用解码像素摘要或唯一缩略图匹配，缩放匹配返回误差值。重复或相似对象无法唯一匹配时保留 `unknown`。`footerPageNumbers` 核对印刷数字。单位、映射条件及示例见[验收速查卡](../../skills/verse-docx-autonomy/references/acceptance-rules.md)。

`verse.render` 默认使用 Word COM 只读取证。它不依赖某个学校模板，返回真实页数、页面尺寸、段落到页的映射、书签、域、目录、题注、内嵌图片和浮动图片。`verse.acceptance` 会在同一轮复用渲染结果，交叉引用或目录需要额外原始证据时一次性加载对应故事范围和段落信息。

```json
{
  "op": "verse.render",
  "args": {
    "includeRawParagraphs": true,
    "includeRawRelations": true
  }
}
```

图片验收同时核对图片类型、锚定段落、题注是否存在、题注与图片是否同页以及题注是否位于图片下方。题注识别支持 `图 1`、`表 3-1`、`Figure 2` 和 `Fig. 2.4`，复合编号保留为 `numberText`，不会被错误转换成单个整数。目录页码同时支持阿拉伯数字和罗马数字，并把目录显示页码与正文目标页分开记录。

## 由文档证据生成修复计划

`verse.repairPlan` 让调用方只声明匹配条件和要写入的格式属性。工具读取实际区间，生成可重复定位的文字锚点，并返回匹配数、跳过原因和格式证据。它不包含字体、字号、章节名或学校模板。

```json
{
  "op": "verse.repairPlan",
  "args": {
    "styleId": "ChildStyle",
    "keys": ["fontSizePt"],
    "where": { "fontSizePt": 14 },
    "inline": { "bold": true }
  }
}
```

文件模式的 `edit` 可以直接接收同一个 `plan`，然后执行锚点解析、版本检查、修改和保存重开验收。仍需提供 `after`，让调用方决定什么结果才算完成。

```json
{
  "version": "<source-sha256>",
  "plan": {
    "styleId": "ChildStyle",
    "keys": ["fontSizePt"],
    "where": { "fontSizePt": 14 },
    "inline": { "bold": true }
  },
  "after": [{
    "op": "verse.ranges",
    "args": { "styleId": "ChildStyle", "keys": ["bold"], "where": { "bold": true }, "anchors": true },
    "path": "total",
    "expect": 1
  }],
  "output": "repaired.docx"
}
```

### 从格式差异定位到可编辑文字

1. 先用 `verse.profile` 查目标样式的格式分布。默认查看字体、字号、粗体和斜体。只查字号时设置 `"keys":["fontSizePt"]`。每组的 `count` 是格式区间数。
2. 将要检查的分组的 `values` 交给 `verse.ranges` 的 `where`，保留原来的样式或段落筛选条件。每项属性都按类型和值精确匹配。加上 `"anchors":true` 可取得文字和位置，供 `verse.format` 回读或交给编辑步骤的 `anchor`。区间用 UTF-16 偏移表示，包含起点，不包含终点。
3. 对照文档样式或调用方的要求确认需要修改的区间。用 `format.apply` 只写目标属性，在 `after` 中复查生效值。相同格式也可能有不同用途，例如标题、强调和公式。

以下请求在仓库样本 `10-01-stored-fields.docx` 里查找域内的粗体区间。

```json
{
  "op": "verse.ranges",
  "args": { "keys": ["bold", "italic"], "where": { "bold": true }, "anchors": true, "limit": 5 }
}
```

遇到特殊符号、域或控件时，SDK 可能把整段返回为空文字片段。工具会在原选区补查生效格式，沿完整字符的边界拆分混合值，再合并相邻的同值区间。每个待补查选区最多读取 129 次。无法解释的混合值会保留为空，并在 `gaps` 记录原因。

`queryUnresolvedPages` 是初次查询未解析的结果批次数，`recoveredSelections` 是补查后属性齐全的原选区数，`splitSelections` 是其中需要拆分的选区数。检查 `unresolvedPages`、`missing`、`blocksWithoutRuns` 和 `gaps` 可定位仍缺少的证据。这里的分页指查询批次。

## 让文档提供比较基准

在 `3-08-style-inheritance.docx` 上运行以下 `audit` 请求。它会把目标文字的实际字号与指定段落样式的解析字号比较。修改样式时无需重写期望数字。

```json
{
  "details": true,
  "checks": [{
    "id": "size-follows-style",
    "op": "verse.format",
    "args": { "text": "I am Child Style", "keys": ["fontSize"] },
    "path": "effective.fontSize.value",
    "expectFrom": { "op": "verse.style", "args": { "id": "ChildStyle" }, "path": "resolvedRun.fontSize" }
  }]
}
```

- 每项填写 `expect` 或 `expectFrom` 之一。支持严格相等 `eq`、包含 `contains`、数值上下界 `gte` 和 `lte`、逐项相等 `every`。数值相等可加绝对容差 `tolerance`。
- 验收中使用 `items.*` 或 `outline.items.*` 时，工具从第 0 项遍历 `verse.*` 视图，`expectFrom` 也会完整读取。逐项检查 `every` 和数组差异会返回观察数、异常数和最多 5 个异常位置。原生操作返回的分页不完整时，应缩小选择范围或请求完整集合。
- `passed` 表示满足条件，`failed` 表示实际值不符，`unknown` 表示无法取得完整证据。空数组的全称断言、缺失路径和缺少生效格式的全局一致性检查都会得到 `unknown`。所有条件通过时 `ok` 才为真。

## 修改现有文件

以下脚本使用前面的 `$cli` 和 `$file`。从查询结果直接取版本和定位信息，预演一次替换。

```powershell
$hit = '{"op":"verse.find","args":{"text":"I am Child Style"}}' | node $cli read $file - | ConvertFrom-Json
$plan = @{
  version = $hit.version
  steps = @(@{ op = 'replace'; anchor = $hit.result.items[0].anchor; args = @{ text = 'I use Child Style' } })
  after = @(
    @{ op = 'verse.find'; args = @{ text = 'I use Child Style' }; path = 'total'; expect = 1 }
    @{ op = 'verse.find'; args = @{ text = 'I am Child Style' }; path = 'total'; expect = 0 }
  )
}
$plan | ConvertTo-Json -Depth 12 | node $cli edit $file -
```

确认预演后给 `$plan.output` 赋一个新文件名，再执行最后一行。输入文件版本采用 SHA-256，空白文档用 `new`。文件模式编辑副本，检查 `before`，依次执行 `steps`，在内存里和保存重开后分别执行 `after`。输出目录需要支持硬链接，目标文件已存在会返回 `EEXIST`。返回的 `version` 可用于继续修改已保存结果。

- 文本重复时从 `verse.find` 选一条完整的 `anchor`。所有锚点必须来自同一输入版本；首次写入前逐个核实，拒绝歧义和会覆盖后续选区的替换。同段不重叠的 `replace` 按实际 UTF-16 长度更新后续偏移，保留步骤和回执顺序。后续步骤复查整段上下文、故事和范围，不能证明一致就停止。若要处理新插入的文本，请重新读取并另起计划。
- 原生操作可直接使用 SDK 的 `args`。支持修订的操作可设置 `changeMode: "tracked"`。需要联动新建对象时，用 `bind` 将早先回执的字段填入本步或验收项的参数。[示例](examples/new.json) 中的 `2.table.nodeId` 对应第 3 步创建的表格。
- `changes` 比较原文和重开版本，`saveDifferences` 比较保存前和重开后。除计数、正文块、顺序、文字范围和格式外，`changedListItems`、`changedSections`、`changedParagraphFlow` 分别统计列表项、节、分页与保持段落选项的变化。分页选项不等于真实页数。对页眉、脚注、域、图片、表格边框等目标，在 `after` 中指定对应的原生读操作和期望值。需要通过项的实测值时加 `details: true`。

### 共享修改的确认

列表、节修复计划返回 `impact`。对自编或拼接的步骤，先用 `read` 调用 `verse.editImpact`，传入最终的 `args.steps`。逐项核对范围，授权覆盖所有可能的连带修改后，再把 `impact.confirmation`（独立读取为 `result.confirmation`）作为 `edit.confirmImpact` 传回。步骤、成员或依据变化须重新检查，确认不能代替版本号和 `after`。

- `lists.setType` 转换整个序列。即使 `matched: 1`，也可能 `affected: 12`。只授权单项时不要确认整组；查看 `mergeGroups` 和 `possibleSplits` 判断邻组能否合并或编号重启是否拆组。列表计划检查项的顺序、文本、非目标层级和受保护序列的标记与路径，节边距和分栏计划检查未请求的属性及其他节。预演、写后、重开各按对应状态核对，越界报 `IMPACT_EXCEEDED`。
- `styles.apply` 和 `styles.create` 涉及文档级定义，和局部 `styles.paragraph.setStyleRef` 不同。引用数只统计可见的正文段落引用及继承样式，不能排除字符链接及其他故事。SDK 2.26 中样式定义的 `fontSize: 38` 在 `resolvedRun.fontSize` 读作 19 磅。
- 其他列表和节原生写操作或动态绑定按 `scope: document` 提示，清单是当前可观测范围，不承诺局部保护。须为允许变化和要保持不变的对象分别提供检查。协作修改可能已同步，失败按已应用前缀处理。

## 接入 MCP 和实时协作

stdio 客户端启动命令为 `node`，参数依次传入本仓库的 `apps/docx-agent/cli.mjs` 绝对路径、`mcp` 和源 DOCX 绝对路径。新建文档将最后一项换成 `--new`。MCP 的 `output` 使用同目录下的单个文件名。在下一次调用中传 `from` 指定这个会话生成的文件，省略时使用初始源。MCP 不需要前端服务。

已有 SDK 文档句柄可直接接入相同的四个入口。

```js
import { bindDocument } from './apps/docx-agent/src/index.mjs';

const run = await bindDocument(client, doc);
const { version, result } = await run('read', { op: 'verse.overview' });
```

绑定句柄需要按当前修订拆稿、验收文件属性或渲染时，支持 `export.toDocx` 的句柄自动导出临时副本。协作宿主可在绑定时提供快照函数。工具在导出前后核对修订号，检查完成后清理副本。

```js
const run = await bindDocument(client, doc, {
  async exportSnapshot({ doc, output }) {
    const result = await doc.save({ out: output, mode: 'review-preserving' });
    if (!result.saved) throw new Error('导出快照失败');
  }
});
```

实时协作使用句柄的修订号。调用 `run('edit', plan)` 直接修改共享文档，保存由宿主处理。每步检查当前版本；失败不自动回滚，已经同步的步骤会保留。用 `details.applied` 核对已确认的前缀，`details.lastVerifiedRevision` 仅表示最后确认的版本，不是重试令牌。重新读取当前内容和版本，仅为剩余修改重新定位、规划及验收，切勿替换版本号后重放整个请求。需要独立文件预演时使用 `runFile(source, 'edit', plan)`。

跨文档章节复制会在导出后复查修订，再调用 SDK `replaceFile` 同步迁入包。宿主可传 `applySnapshot({doc,version,data})`，将期望修订比较和替换纳入覆盖所有写入方的同一调度，并返回替换回执。SDK 默认替换接口不提供原子的期望修订参数。复制后应重新读取块 ID，协作接入条件见[协作与恢复](../../skills/verse-docx-autonomy/references/live-collab.md)。

## 回归检查

本次[验收记录](THESIS-VALIDATION.md)列出组合稿、协作导出、旧稿、长稿和语料结果，以及仍需人工核对的项目。

```powershell
pnpm test:docx-agent
pnpm --filter @verse/docx-agent test:corpus
```

第一组覆盖验收判定、定位、格式、表格、交叉引用、修订、批注、文件发布、MCP 和实时协作。第二组遍历仓库中的 Word 兼容性样本，核对操作目录、格式证据、表格和引用，并逐份验证源文件哈希。

### Word 和真实模板回归

在安装了 Microsoft Word 的 Windows 主机上准备 `python-docx` 和 `Pillow`，然后在仓库根目录执行以下命令。脚本会生成 9 份合成测试稿。

```powershell
python -X utf8 -B apps/docx-agent/test/make-thesis-fixtures.py
$env:VERSE_TEST_WORD = '1'
pnpm --filter @verse/docx-agent test
```

另设 `VERSE_TEST_PDF=1` 可验证外部 PDF 哈希、图片坐标、缩放匹配、重复对象、表格和节边界以及页脚页码，需要 Python、python-docx 与 PyMuPDF。启用 `VERSE_TEST_LIBREOFFICE=1` 可实测跨页目录的生成、回填、重复表头及图题位置。复杂章节迁移还覆盖包依赖、连续复制、SDK 保存重开和双客户端同步。

如需同时验证杭州电子科技大学计算机类和管理类模板，把两份原件分别命名为 `hdu-computing.docx` 和 `hdu-management.docx`，在测试前将 `VERSE_TEMPLATE_DIR` 设为所在目录的绝对路径。测试在临时副本中编辑，重开后复查分节属性并核对原件哈希。

## 论文验收与恢复

按同一文档版本依次核验 `opening-report.acceptance.json` 的结构、`opening-report.fine.acceptance.json` 的格式和引用、`opening-report.exact.acceptance.json` 的 Word 页级证据。根据实际要求调整示例规则。盲审时用 `requiredText` 的 `scope: "document"` 检查身份信息，核对 `coverage.scanned` 和 `coverage.missing`。图片中的文字与嵌入文件需要另行检查。

不同院系或交付阶段的规则可参考 [甲校盲审示例](../../examples/thesis/school-a.profile.json)和[乙校署名示例](../../examples/thesis/school-b.profile.json)。在 `sources` 中记录规范版本、条款和生效阶段。同一要求使用相同 ID，便于发现来源冲突。报告将必检项列入 `required`，建议项列入 `advisory`。缺少必检证据或来源冲突时，`acceptance.ok` 为 `false`，命令返回 2。

```powershell
node examples/thesis/verify-opening-report.mjs input.docx examples/thesis/school-a.profile.json profile.result.json
```

`read` 退出 0 表示调用成功。验收时查看 `result.ok`、`failed` 和 `unknown`。`evidenceMode` 默认 `failures`，保留问题行和每组前两条成功样本。`summary` 返回计数，`full` 返回全部行，`debug:true` 附排版属性来源。`includeEvidence:false` 省略证据。用 `path:"results.0.evidence"` 可查看原始行序。`typography.text` 默认为去掉首尾空白后的精确匹配，`match` 也可选 `includes` 或 `startsWith`。已定位的部分错误会提供 `suggestedFix` 供复核。

专项修复计划把 `steps` 传给 `edit`，每批最多 100 步。段落修复在同一版本内用 `next` 浏览，每批写后从偏移 0 重算，将上一批的 `signature` 传给 `previousSignature`。遇到 `NO_PROGRESS` 时停止并检查回读结果。核对目标、相邻段落、分节、列表和 `saveDifferences`。图片说明优先采用调用方提供的描述，题注需核对完整题名、编号及 SEQ 域。协作发生冲突时，核对已同步步骤后仅重建剩余操作，由宿主导出同修订的隔离副本进行文件和页级终检。
