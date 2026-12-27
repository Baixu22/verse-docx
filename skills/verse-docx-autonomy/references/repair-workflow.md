# 协作写入、修复与精确分页

## 起稿或修复

读取源版本和目标当前属性。空白起稿用 `verse.thesisPlan`，保留 `before`，核对图文说明、表格、摘要、章节顺序、文献和后置材料。计划只绑定本批回执，不猜已有表格或标题地址。超出 100 步时分批提供材料，后续在已有稿上编辑。

已有稿按需用 `verse.paragraphRepairPlan`、`verse.mediaRepairPlan`、`verse.captionRepairPlan`、`verse.tocRepairPlan`、`verse.listRepairPlan`、`verse.sectionRepairPlan`。审查地址、锚点、跳过项与证据。专项计划传 `edit.steps`；只有通用 `verse.repairPlan` 的输入放入 `edit.plan`。

对列表、节或共享样式，先查计划的 `impact` 或按最终步骤运行 `verse.editImpact`，比较选中和受影响的成员、合并拆分、节范围与样式继承。仅在授权覆盖所有对象时，将同版本同计划的 `confirmation` 传给 `confirmImpact`。单项授权不能改整个序列，文档级操作也要检查受保护的对照项。

## 写入与恢复

- 先查 `catalog`，优先原生段落、样式、列表、表格、节、图片和题注操作。同版本解析文本锚点，替换范围不重叠。新插入内容使用回执目标或重新定位。不要猜测 XML ID。只有 SDK 明确缺少所需能力时才考虑最小范围包处理，记录原因并重新执行结构和精确检查。
- `verse.insertEquation` 直接传 `latex` 或 `omml` 二选一，不传 `anchor/bind`。前者只支持部分符号、上下标、花括号分式和平方根，不带公式定界符；后者只接受单个受限 `m:oMath`。默认追加居中段，可给 `target` 和 `placement`，或用 `inline:{blockId,offset}` 行内插入。独立段的 `number` 是静态标签，不是自动编号。不能用普通文本或图片冒充可编辑公式。
- `edit` 传 `version/before/steps/after`。新文件版本为 `new`。文件将 `savedAfter` 合入 `after`，预演后输出到新路径，重开核对 `changes/saveDifferences`、完整目标、相邻段落、节、列表和流向。检查题注全文、SEQ 指令、编号和图片实际说明。
- 分批每次最多 100 步，仅在同版本浏览时沿用 `next`。段落修复每批后重新读取，从 `offset:0` 开始，将上轮 `signature` 传为 `previousSignature`；遇 `NO_PROGRESS` 停下检查。最后重扫，确认剩余步骤为零。
- 活文档执行相同结构计划，检查 `after` 和同伴同步。失败不会回滚；查 `details.applied`、失败步骤和可能的 `partialEquation/partialToc`，重读修订和最新内容，只重建未完成操作。宿主导出已确认的同修订副本后，用其文件版本核验 `after + savedAfter`，另做实际分页。不能把本地文件检查冒充共享写入。

## 目录与 Word 证据

`verse.insertToc` 在标题之前建立 Word 目录，需给 `beforeHeading` 和 `depth`。SDK 不支持该复合目录上下文时会改用原生简单域。简单域标题缓存不是页码证据。在导出件上读 `verse.tocRepairPlan`，按 `mode:"all"` 重建目录与页码链接，再做终检。完整目录只修页码时可单独传文件 `edit.finalize:{tocPageNumbers:true}`，同时给出版本和明确的 `after`，例如 `toc` 规则启用 `verifyPageTargets:true`。不要动态绑定终检条件。

终检仅修改候选副本内目录的 PAGEREF 结果，最多三轮 Word 排版；缺 Word、目标歧义、缓存不受支持或不收敛时不得发布。检查 `finalization.tocPageNumbers` 的更新数、轮数、目标数、PDF 指纹与 `sourceSha256`。输出版本和证据必须对应。

Windows 桌面版 Word 提供精确证据。使用 `verse.render` 取证，或根据要求在同一重开件运行基础、细项和精确检查，例如：

```powershell
node examples/thesis/verify-opening-report.mjs input.docx examples/thesis/opening-report.exact.acceptance.json exact.result.json
```

保留页数、段落映射、书签、域缓存、目录项、题注与图片锚点位置和 PDF 哈希。结构证据不替代分页。用 `path` 或 CLI 请求后的 `--full` 检查细节。MCP 截断时从 `chunk:{offset:0,version}` 开始，后续带上 `digest`，用 `nextOffset` 作为下一次偏移，拼接 `text` 后再解析。版本或摘要变化时重读。
