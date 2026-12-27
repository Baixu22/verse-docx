# 验收规则与送审清单

## 规范和版本

单组规则用 `verse.acceptance`，传 `rules` 和 `includeEvidence:true`。每条提供唯一 `id`、`kind`、`args` 和可选 `severity`。逐条核对，不以命令返回码代替结果。查契约用 `catalog` 的 `{"op":"verse.acceptance","param":"rules"}`，再查 `rules.tableLabels` 等。未知键、冲突选择器、错误上下界和无效正则是输入错误，修正输入，不删条件。编辑前固定规则，不用回执动态绑定。

多来源送审用 `verse.submissionCheck`。复制仓库 `apps/docx-agent/examples/submission.json` 到工作目录，按真实材料填写学校、专业、阶段、来源、版次、条款与适用阶段。不同来源对同一事项用相同 ID。逐阶段提供非空 `requiredRules` 和必要的 `manualChecks`。读取示例：

```powershell
node apps/docx-agent/cli.mjs read input.docx '@submission.json' --full
node examples/thesis/verify-opening-report.mjs input.docx examples/thesis/school-a.profile.json profile.result.json
```

第二条适用于传统规则集或配置，输出选未占用路径；退出码 2 表示已生成报告但未通过。Node 可用 `compileProfile`、`verifyProfile`。核对文件版本、`provenance`、`conflicts`、`missingRules`、`stageMissing` 和 `unresolved`。阶段缺失、空必检、同项规范冲突、缺结果、必检失败或未知均不能自动通过。所有错误级规则都列入 `required`，提醒单列 `advisory`，不用建议项替代必检。即使 `automatedOk:true`，仍有人工项时 `ok:false`；保留人工项并另记审阅结论。

## 选规则和取证

- **盲审**：署名和匿名稿分开。用 `blindReview`，传已知姓名、学号、邮箱等 `identities`，可加 `placeholderPatterns`。查保存包中正文、页眉页脚、注释、批注、属性、身份标记和占位符。报告命中位置及 `coverage` 缺口，不复述敏感词；图片、嵌入文件和间接身份线索需人工复核。
- **文本与大纲**：`requiredText` 按块统计不重叠的字面或 Unicode 正则命中；正则必须消耗文本，`unit:"blocks"` 统计命中块。全稿排除用 `scope:"document"` 且不限定 `regions`，`extracted` 只查 SDK 正文。`abstract` 用唯一标题和关键词标签界定区间，指定字数单位、分隔符和关键词数。`outline.order` 可取 `any/subsequence/exact`，每项消耗一个标题；旧参数 `exactOrder:true` 要求整个大纲一致。`counts` 给 SDK 计数字段及期望或上下界。
- **表格**：表序号、行、列从 0 起。`tableLabels` 共享与单项范围必须一致；用 `value` 或 `tableStructure.items[].cells[].text` 验证具体值。`emptyCells` 仅限制空单元格数量。`dateOrder` 在包含两端的行范围内每行只允许一个有效中文年月日，按非递减顺序排列；显式排除表头和尾行。
- **格式与页面**：`paragraphFormat.items` 的 `text/styleId/type/where` 在计数前筛选，断言写入 `properties`，避免过滤掉违规项。用 `listIntegrity` 检查列表层级、顺序与标记。`sectionGeometry` 的长度按英寸，允许半个 twip 的存储舍入，列数和开关精确比较。`typography` 区分中西文字体、固定或最小行距的 twip 与自动行距的 1/240 行、缩进的 twip 与百分之一字符。`runningStories` 按零起始节号查默认、首页和偶数页定义、关联方式与页码重启。未解析主题字体不能判通过。
- **引文与公式**：`numbering` 检查正文或书目序列。`citationCoverage` 检查数字区间、重复书目键、缺项及未引项。作者年份模式 `style:"authorYear"` 自定义正则第 1、2 组捕获姓和年。`sourceEntries` 给完整 `{key,text}` 清单；数字键配不含编号的条目，`姓|年份` 配完整条目。比对不能证明来源真实。检查未解析条目和原生域。`equations` 验证 OMML 数量、对齐与同段或下一段的编号；用 `requireNumbered` 和 `numberPattern` 指定格式，不判数学正确性。
- **真实分页**：`layout` 仅估算。精确证据用 `pagination` 与 `paginationLayout` 结合使用。表序号、节序号从 0 起，物理页从 1 起。用 `spansPages` 验证是否跨页，`repeatHeaderWhenSplit:true` 对跨页表交叉核对 Word 与文档包的连续表头配置。用 `tableStructure.items` 的 `repeatHeaderRows:[0]` 单独检查存储定义。续表标签可用 `captions` 的 `{"exact":false,"items":[{"prefix":"续表","start":1,"end":1,"contiguous":true}]}`。定义和标签不证明逐页实际展示。结合 `imageAnchors` 和 `mediaAccessibility` 核对替代文字、图题同页和相对位置。
- **目录和域**：`toc` 检查目录存在、条目、显示页与目标映射。`crossReferences` 与 `fieldIntegrity` 检查目标、缓存和完整性。`verse.fields` 的 `coverage.projected` 表示投影数；文本框重叠投影时 `distinctCandidates` 不是已证实的域总数。

证据检查应覆盖完整清单，不能只看预览。缺页、缺 Word、未解析投影或无法定位的来源是 `unknown`，不是零或通过。已有确定反例时保留失败结论。
