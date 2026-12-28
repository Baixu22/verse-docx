# 分阶段送审与盲审

将 `apps/docx-agent/examples/submission.json` 复制到工作目录。按学校、专业、阶段填写来源、版次、条款和适用范围。多来源同一事项使用相同 ID。每个阶段列出非空 `requiredRules` 和所需 `manualChecks`。

```powershell
node $cli read $inputDoc "@$work\submission.json"
node "$VERSE_ROOT\examples\thesis\verify-opening-report.mjs" $inputDoc "$work\school.profile.json" "$work\result.json"
```

第一条用 `verse.submissionCheck`。第二条用于已有传统规则集或配置，输出用新路径，退出码 2 表示已经生成未通过的报告。Node 可用 `compileProfile` 和 `verifyProfile`。

核对 `provenance`、`conflicts`、`missingRules`、`stageMissing`、`unresolved` 和文件哈希。`required` 列出错误级规则，`advisory` 单列提醒。`automatedOk` 只表示自动项结果。存在 `manualChecks` 时工具保留 `ok:false`，另附人工审阅结论。

署名稿与匿名稿分开。`blindReview` 的 `identities` 接受已知姓名、学号和邮箱等，`placeholderPatterns` 可补充占位符。检查正文、页眉页脚、注释、批注和属性。报告只写命中位置与 `coverage` 缺口。图片、嵌入文件、间接身份线索需人工复核。
