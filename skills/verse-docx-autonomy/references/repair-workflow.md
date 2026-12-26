# Repair and exact-pagination workflow

## Read and plan

1. Compute or read the source version.
2. Run focused views that identify the target and its current properties.
3. Generate a repair plan with `verse.paragraphRepairPlan`, `verse.mediaRepairPlan`, `verse.captionRepairPlan`, `verse.tocRepairPlan`, `verse.listRepairPlan`, `verse.sectionRepairPlan`, or `verse.repairPlan`.
4. Review the generated target addresses, anchors, skipped items, and evidence.

## Apply and verify

Use `edit` with a source `version`, optional `before` checks, the generated `steps`, and `after` checks. Each mutation should use the native operation named by the plan. Inspect receipts and preserve the applied prefix if a step fails.

After saving, reopen the output DOCX and rerun the acceptance rules. The output is complete only when the reopened document passes the requested checks and the source version has not changed during the operation.

## Exact Word evidence

Use the exact acceptance profile when page-level facts matter.

```powershell
node examples/thesis/verify-opening-report.mjs `
  'input.docx' `
  examples/thesis/opening-report.exact.acceptance.json `
  exact.result.json
```

Exact evidence may include Word page count, paragraph page mapping, field and bookmark resolution, TOC entries, caption pages, image anchor placement, caption-relative position, and a PDF SHA-256. Keep that evidence alongside structural SDK evidence. A structural result can prove an address or relationship while Word evidence proves final pagination.

## Capability fallback

Use the catalog to discover the current operation and capability before choosing a fallback. Prefer native SDK operations. If the needed operation is unavailable, record the unavailable capability and use the smallest possible OOXML fallback only when the task requires it. Reopen the document and rerun both structural and exact checks after any fallback.
