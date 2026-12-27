# Repair and exact-pagination workflow

## Read and plan

1. Compute or read the source version.
2. Run focused views that identify the target and its current properties.
3. Generate a repair plan with `verse.paragraphRepairPlan`, `verse.mediaRepairPlan`, `verse.captionRepairPlan`, `verse.tocRepairPlan`, `verse.listRepairPlan`, `verse.sectionRepairPlan`, or `verse.repairPlan`.
4. Review the generated target addresses, anchors, skipped items, and evidence.
5. For list or section writes and shared style definitions, inspect the plan's `impact` or run `verse.editImpact` with the final `steps`. Compare selected and affected members, possible merges or splits, section ranges, and inherited style consumers. If only one item was authorized, do not confirm a sequence conversion. For document scope, explicitly check unaffected controls as well as the intended result. Only pass the reviewed `confirmation` as `edit.confirmImpact` for those same steps and version.

## Apply and verify

Use `edit` with a source `version`, optional `before` checks, the generated `steps` and `after` checks. Pass specialized plans as `steps`. Reserve `edit.plan` for the generic `verse.repairPlan` input. Verify full target values and protected neighbors, including shared lists, sections and paragraph flow. Compare `changes` and `saveDifferences` after reopening.

For paragraph repairs, keep each edit within 100 steps. Use `next` only while browsing the same revision. After each batch, read the new revision, restart at `offset:0` and pass the prior `signature` as `previousSignature`. Stop on `NO_PROGRESS` and inspect the affected paragraphs. Recheck the entire caption description, its SEQ instruction and number, or the image's stored description as applicable. Confirm a repeat scan generates zero steps.

For live edits, validate structural properties on the bound handle. On failure, inspect `details.applied` and the latest peer changes. Read the current revision, resolve anchors again and rebuild only the outstanding steps. Use a snapshot exported by the owner at the verified revision for package or Word checks.

## Read the complete result

Use `path` to inspect a failed rule's evidence or add `--full` after the CLI request. For a truncated MCP read, request a stable value with `chunk:{offset:0,version}`, then repeat with the same version, returned `digest` and `nextOffset` as the new offset. Concatenate `text` in order before parsing JSON. Restart on a revision or digest change.

## Exact Word evidence

Use the base, fine and exact opening-report examples as complementary checks when the requirements apply. Run all applicable checks on the same reopened file. Exact pagination requires Word on Windows. Confirm that the source hash of the evidence matches the saved version.

```powershell
node examples/thesis/verify-opening-report.mjs `
  'input.docx' `
  examples/thesis/opening-report.exact.acceptance.json `
  exact.result.json
```

Exact evidence may include Word page count, paragraph page mapping, field and bookmark resolution, TOC entries, caption pages, image anchor placement, caption-relative position, and a PDF SHA-256. Keep that evidence alongside structural SDK evidence. A structural result can prove an address or relationship while Word evidence proves final pagination.

## Capability fallback

Use the catalog to discover the current operation and capability before choosing a fallback. Prefer native SDK operations. If the needed operation is unavailable, record the unavailable capability and use the smallest possible OOXML fallback only when the task requires it. Reopen the document and rerun both structural and exact checks after any fallback.
