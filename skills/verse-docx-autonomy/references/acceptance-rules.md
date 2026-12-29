# 高频验收规则速查卡

将下列请求保存为 UTF-8 文件，用 `node $cli read $inputDoc "@$work\check.json"` 执行。复制适用的规则，按真实规范填写。每条 `id` 唯一，编辑前固定 `args`，验收条件不可绑定写入回执。

```json
{
  "op": "verse.acceptance",
  "args": {
    "evidenceMode": "failures",
    "rules": [
      {"id":"title","kind":"typography","args":{"text":"研究背景","match":"equals","properties":{"eastAsia":"黑体"}}},
      {"id":"body","kind":"typography","args":{"styleId":"BodyText","properties":{"eastAsia":"宋体","ascii":"Times New Roman","line":360,"lineRule":"auto","firstLineChars":200}}},
      {"id":"cite","kind":"citationCoverage","args":{"heading":"参考文献","requireAllReferenced":true,"requireSuperscript":true,"excludePatterns":["^\\[0,1\\]$"]}},
      {"id":"math","kind":"equations","args":{"min":3,"max":3}},
      {"id":"table","kind":"tableStructure","args":{"items":[{"tableOrdinal":0,"rows":2,"columns":2,"repeatHeaderRows":[0],"cells":[{"row":0,"column":0,"text":"名称"}]}]}},
      {"id":"margin","kind":"sectionGeometry","args":{"margins":[{"sectionIndex":0,"left":1.25,"right":1}]}},
      {"id":"order","kind":"outline","args":{"items":[{"text":"研究背景","level":1}],"order":"subsequence"}}
    ]
  }
}
```

| 检查 | 参数与判读 |
| --- | --- |
| `typography` 标题与样式 | `text` 默认去掉首尾空白后精确匹配。前缀用 `startsWith`，子串用 `includes`。同名段落用 `styleId` 或 `nodeIds:["7CC50DB4"]` 区分，后者是保存包的 `w14:paraId`。多个条件取交集。 |
| `paragraphFormat` | `items[].text` 默认子串匹配，`match:"equals"` 去首尾空白精确匹配，可选 `startsWith` 或 `includes`。`regex:true` 不与 `match` 同用。`where` 筛选，`properties` 断言。用 `verse.paragraphs` 查 `direct`、`resolved`、`styleProperties`、`defaults` 的实际路径。未知路径报错，合法属性缺证据才记 `unknown`。 |
| 字体 | 纯中文标题按 `eastAsia` 检查字体，`fontSizePt:12` 表示 12 磅。每个文字片段按实际字符检查字体，不适用的属性列入 `notApplicable`。主题字体从与文档关联的主题和语言设置解析。缺少适用字体的证据会记为 `missing`。 |
| 段距、行距与缩进 | `typography` 读保存的 XML，`before:120` 为段前 6 磅，`after` 同单位，可加 `alignment:"both"` 和 `bold:true`。 `lineRule:"auto"` 每行 240，`line:360` 为 1.5 倍行距。`exact/atLeast` 和 `left/firstLine` 用 twip，20 twip 为 1 磅。`firstLineChars:200` 为两字符，不能同时断言 `firstLine`。 |
| 引文 | `requireAllReferenced` 默认 `true`，每条书目都须被引用。默认标题也识别“一、参考文献”。自定义标题用完整 `heading`，或改用 `headingPattern:"^文献目录"`。找不到标题时查 `reason`。`[注]` 等记入 `ignored` 并给警告，数字区间用 `excludePatterns` 排除。`requireSuperscript` 逐段检查数字文本引用覆盖的所有文字片段，需保存件。 |
| 书目 | `sourceEntries` 逐条核对 `{key,text}`，数字键对应去掉编号的条目。`style:"authorYear"` 使用 `姓\|年份` 键，自定义正则第 1、2 组捕获姓与年。来源真实性需另核。 |
| 原生公式 | `equations` 统计正文及表内的 `m:oMath`。全为独立公式时可加 `alignment:"center"`、`requireNumbered:true` 和 `numberPattern`。混有行内公式时不要把独立段编号要求施加到全部公式。 |
| 表格与节 | 表、行、列、节从 0 起。`repeatHeaderRows:[0]` 查保存定义。`dateOrder` 行范围包含两端，排除表头。页边距按英寸，允许半个 twip 的舍入。 |
| 三线表 | `tableBorders` 验顶底线、首行下线和其余冲突线，`fontSizePt` 查文字运行的直设字号。`tableShading` 验表和格的直设底纹。按[写入配方](repair-workflow.md)合并结构和内容断言。 |
| 纸张与页脚 | `sectionGeometry` 的 `pageWidth/pageHeight` 用英寸，省略 `sectionIndex` 检查所有节。A4 可填 8.26772 和 11.69291。`runningStories.items` 可检查 `alignment:"center"`，有 PAGE 时检查其所在段。 |
| 正文与大纲 | `requiredText` 跨文档查禁用词时用 `scope:"document"` 且不限定 `regions`。`outline.order` 取 `any/subsequence/exact`。`paragraphFormat.items` 中选择条件用于筛选，需断言的属性放进 `properties`。 |
| 分页 | `layout` 是估算。`pagination` 取真实物理页，从 1 起。仅核页数时显式传 `requireMappedBlocks:false`。`paginationLayout` 在 Word 查表格与节坐标，在 LibreOffice 或 PDF 查已定位的表格边界和节边界。`repeatHeaderWhenSplit:true` 核对表头定义，PDF 还要求每页数据上方有对应表头文字。定位不全时返回 `unknown`。 |

## 避免混用段落单位

`format.paragraph.setSpacing` 写入 `before:120,line:300,lineRule:"auto"` 后，在同一段上可分别核对 SDK 与保存包。前者段距按磅、自动行距按倍数。避免把裸路径 `spacing.before` 用作断言。

```json
{"op":"verse.acceptance","args":{"rules":[
  {"id":"model","kind":"paragraphFormat","args":{"items":[{"text":"研究背景","match":"equals","max":1,"properties":{"direct.spacing.before":6,"direct.spacing.line":1.25}}]}},
  {"id":"stored","kind":"typography","args":{"text":"研究背景","properties":{"before":120,"line":300,"lineRule":"auto"}}}
]}}
```

## 渲染与印刷页码

`verse.render`、`verse.acceptance` 和 `verse.submissionCheck` 在 `args` 选引擎。`verse.toc`、`verse.media`、`verse.captions` 和 `verse.crossReferences` 加 `exact:true` 后也使用所选引擎。默认 `word` 使用 Windows 桌面 Word。`libreoffice` 使用独立用户目录无界面导出。PDF 取证和印刷页码检查需 Python 与 PyMuPDF，程序位置可设 `VERSE_SOFFICE` 和 `VERSE_PYTHON`。不同引擎排版可能不同，回填与复核用同一引擎。

```json
{"op":"verse.acceptance","args":{"engine":"libreoffice","rules":[
  {"id":"cover","kind":"runningStories","args":{"items":[{"sectionIndex":0,"area":"footer","variant":"first","first":true,"pageField":false},{"sectionIndex":0,"area":"footer","variant":"default","alignment":"center","pageField":true}]}},
  {"id":"printed","kind":"footerPageNumbers","args":{"firstPage":2,"blankBefore":true,"start":2,"bottomPt":60}}
]}}
```

`firstPage` 和可选 `lastPage` 是物理页，`start` 是首个印刷数字。上例逐页检查底部 60 磅的独立十进制页码，封面留空，第 2 页印 2。单独附录可从第 1 页印 1。检查扫描件、罗马数字或复杂组合页脚时需另行核对。

已有同一版 DOCX 导出的 PDF 时，保留导出时记录的两份 SHA-256。下例走本地 `read`。MCP、会话和程序调用用 `pdf.data` 传 Base64。文件对指纹只用于检测文件变化，配对来源以导出记录为准。

```json
{"op":"verse.render","args":{"engine":"pdf","pdf":{"path":"<PDF绝对路径.pdf>","sourceSha256":"<DOCX的sha256>","sha256":"<PDF的sha256>"}},"pick":["engine","pageCount","pdf","diagnostics"]}
```

LibreOffice 和外部 PDF 按唯一文本行、连续换行文本或大纲标题定位，结合 DOCX 中的书签、域和节定义核对目标。`toc.verifyPageTargets:true` 同时支持原生目录和静态超链接目录，逐项比较目标标题及印刷页码。`crossReferences` 检查 REF、PAGEREF 和 NOTEREF 的完整性、缓存及目标解析，PAGEREF 还核对目标页码。

图片按解码像素摘要匹配到 PDF 坐标。导出时缩小的栅格图可按同比例缩略图误差匹配，回包标注 `evidence` 和 `meanSquaredError`。源图及 PDF 出现位置均须唯一，相似图和重复图保留为待核。`imageAnchors` 结合相邻图题检查同页及上下位置。表格使用完整边界行或唯一整表文本定位，跨页表额外量取重复表头。节只使用已定位的边界内容，缺失页坐标时返回 `unknown`。裁剪、旋转、矢量图或文字重复导致无法定位时，可选 Word 再取证。

## 读报告

默认 `failures` 保留问题行和每组前两条成功样本。`summary` 只看计数，`full` 保留全部行，`debug:true` 附排版属性来源。`includeEvidence:false` 省略证据。`unknown` 表示证据不足，查 `reason`、`missing` 和覆盖缺口。若有 `suggestedFix`，先核对当前版本、位置和作用范围，再作为候选步骤执行，并重跑同一组规则。

超限摘要的 `rules` 先列规则状态、计数和最多三条例外。完整请求结果在 `fullReportPath`。若需要所有成功行，请在请求中先选 `full`。一组检查的样本数量不会影响验收结果。
