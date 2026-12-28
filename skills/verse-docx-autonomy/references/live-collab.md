# 实时协作与恢复

1. 用 `apps/docx-agent/src/index.mjs` 的 `bindDocument(client, doc)` 绑定当前 SDK 句柄。读 `verse.overview` 取得修订号，执行同一份 `before/steps/after`。支持 `export.toDocx` 的句柄可按需导出当前修订的隔离快照，核对包属性和分页。协作宿主可用 `bindDocument(client, doc, { exportSnapshot })` 提供导出函数。函数收到 `{doc,version,output}`，将该修订保存到指定临时路径，失败时抛错。示例见仓库 `apps/docx-agent/README.md` 的“接入 MCP 和实时协作”。
2. `verse.insertEquation` 同步段落和原生公式。共享的 `verse.compose` 与 `tables.setCellContent` 保留可编辑的 Word 富文本内容控件，避免 SDK 2.26 解除控件后打乱旧段顺序。共享单元格写入针对单段单元格。另一端复查正文顺序、表格坐标、公式和修订。
3. 失败时活文档可能保留已写步骤。查 `details.applied`、`step`、`lastVerifiedRevision` 及 `partialEquation/partialToc/partialCompose/partialTable/partialControl`，重新读取最新修订，只重建未完成步骤。
4. 宿主从已确认的同一修订导出独立副本。记录该修订与文件哈希，针对副本检查 `after` 和 `savedAfter`，再做精确分页。共享修订变化后重新导出取证。
