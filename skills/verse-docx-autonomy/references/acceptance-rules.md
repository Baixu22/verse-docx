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
| 标题与样式 | `text` 默认去掉首尾空白后精确匹配。前缀用 `startsWith`，子串用 `includes`。同名段落用 `styleId` 或 `nodeIds:["7CC50DB4"]` 区分，后者是保存包的 `w14:paraId`。多个条件取交集。 |
| 字体 | 纯中文标题按 `eastAsia` 检查字体，`fontSizePt:12` 表示 12 磅。每个文字片段按实际字符检查字体，不适用的属性列入 `notApplicable`。主题字体从与文档关联的主题和语言设置解析。缺少适用字体的证据会记为 `missing`。 |
| 行距与缩进 | `lineRule:"auto"` 每行 240，`line:360` 为 1.5 倍行距。`exact/atLeast` 和 `left/firstLine` 用 twip，20 twip 为 1 磅。`firstLineChars:200` 为两字符，不能同时断言 `firstLine`。 |
| 引文 | `requireAllReferenced` 默认 `true`，每条书目都须被引用。默认标题也识别“一、参考文献”。自定义标题用完整 `heading`，或改用 `headingPattern:"^文献目录"`。找不到标题时查 `reason`。`[注]` 等记入 `ignored` 并给警告，数字区间用 `excludePatterns` 排除。`requireSuperscript` 逐段检查数字文本引用覆盖的所有文字片段，需保存件。 |
| 书目 | `sourceEntries` 逐条核对 `{key,text}`，数字键对应去掉编号的条目。`style:"authorYear"` 使用 `姓\|年份` 键，自定义正则第 1、2 组捕获姓与年。来源真实性需另核。 |
| 原生公式 | `equations` 统计正文及表内的 `m:oMath`。全为独立公式时可加 `alignment:"center"`、`requireNumbered:true` 和 `numberPattern`。混有行内公式时不要把独立段编号要求施加到全部公式。 |
| 表格与节 | 表、行、列、节从 0 起。`repeatHeaderRows:[0]` 查保存定义。`dateOrder` 行范围包含两端，排除表头。页边距按英寸，允许半个 twip 的舍入。 |
| 正文与大纲 | `requiredText` 跨文档查禁用词时用 `scope:"document"` 且不限定 `regions`。`outline.order` 取 `any/subsequence/exact`。`paragraphFormat.items` 中选择条件用于筛选，需断言的属性放进 `properties`。 |
| 分页 | `layout` 是估算。Windows 桌面 Word 的 `pagination`、`paginationLayout` 提供真实分页，物理页从 1 起。`repeatHeaderWhenSplit:true` 交叉检查跨页与表头定义，逐页视觉效果另查。 |

## 读报告

默认 `failures` 保留问题行和每组前两条成功样本。`summary` 只看计数，`full` 保留全部行，`debug:true` 附排版属性来源。`includeEvidence:false` 省略证据。`unknown` 表示证据不足，查 `reason`、`missing` 和覆盖缺口。若有 `suggestedFix`，先核对当前版本、位置和作用范围，再作为候选步骤执行，并重跑同一组规则。

超限摘要的 `rules` 先列规则状态、计数和最多三条例外。完整请求结果在 `fullReportPath`。若需要所有成功行，请在请求中先选 `full`。一组检查的样本数量不会影响验收结果。
