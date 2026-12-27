---
name: verse-docx-autonomy
description: Use the Verse DOCX agent to inspect and repair Word files or live documents, verify thesis requirements by school and submission stage, and check exact Word pagination. Apply when edits need native SDK operations or evidence for individual acceptance rules.
metadata:
  short-description: Structured DOCX acceptance and native repair
---

# Verse DOCX Autonomy

Use this skill for DOCX inspection, acceptance, and repair in this repository. The workflow is template-independent. Infer document structure from evidence and caller-provided rules instead of assuming a university format, fixed heading names, or fixed fonts.

## Entry points

Run commands from the Verse DOCX checkout containing `apps/docx-agent/cli.mjs`. An installed skill contains the instructions. The checkout provides the executable and examples. If its dependencies are missing, run `pnpm install --frozen-lockfile --filter @verse/docx-agent` there.

- CLI: `node apps/docx-agent/cli.mjs`
- Node API: `apps/docx-agent/src/index.mjs`
- Acceptance examples: `examples/thesis/`
- Detailed rule shapes: [references/acceptance-rules.md](references/acceptance-rules.md)
- Repair and exact-pagination workflow: [references/repair-workflow.md](references/repair-workflow.md)

Start with a focused read and retain the returned `version`. In PowerShell, use stdin for JSON requests.

```powershell
'{"op":"verse.overview"}' | node apps/docx-agent/cli.mjs read input.docx -
'{"op":"verse.acceptance","param":"rules.tableStructure"}' | node apps/docx-agent/cli.mjs catalog input.docx -
```

## Inspection sequence

Start with the smallest useful evidence set and expand only when the task requires it.

1. Read `verse.overview` for counts and outline.
2. Read `verse.content`, `verse.paragraphs`, and `verse.tables` for stable block IDs, headings, table coordinates, cell coverage, and text.
3. Read `verse.lists` for list sequence IDs, markers, ordinal paths, levels, and optional native numbering state.
4. Read `verse.sections` for page size, margins, columns, usable geometry, section ranges, and header/footer references.
5. Read `verse.fields`, `verse.references`, `verse.crossReferences`, `verse.captions`, `verse.toc`, `verse.media`, and `verse.relations` when fields, references, captions, contents, images, or relationship integrity matter.
6. Use `verse.render` or `examples/thesis/verify-opening-report.mjs` when real Word pagination, page targets, image placement, or caption-relative positions are acceptance inputs.

Keep evidence structured. Prefer node IDs, block addresses, ranges, relation edges, cached field values, and explicit diagnostics over screenshots or raw OOXML dumps.

## Acceptance

Use the caller's requirements. For a school or department profile, select the program, edition and submission stage first. Read [the rule reference](references/acceptance-rules.md) for profiles, blind review, typography, tables, equations and citations. Treat the school and opening-report examples as sample data.

Use `verse.acceptance` for pass, fail, and unknown results. Preserve the distinction.

- `passed` means the evidence satisfies the supplied condition.
- `failed` means sufficient evidence exists and the condition is not satisfied.
- `unknown` means the requested evidence or host capability is unavailable.

Check each required rule on the same version. A successful `read` can contain failed or unknown results. Report their IDs and any unscanned regions. For profiles, separate `required` from `advisory` and report conflicting sources. Only report compliance when every applicable requirement has passing evidence and conflicts are resolved.

For exact pagination, keep Word evidence separate from structural SDK evidence. Record page count, paragraph-to-page mapping, bookmark and field resolution, TOC entries, caption pages, image anchors, and the PDF hash when available.

## Repair

Prefer evidence-driven repair plans.

- Paragraphs: `verse.paragraphRepairPlan`
- Media: `verse.mediaRepairPlan`
- Captions: `verse.captionRepairPlan`
- TOC: `verse.tocRepairPlan`
- Lists: `verse.listRepairPlan`
- Sections: `verse.sectionRepairPlan`
- Generic formatting: `verse.repairPlan`

Read [the repair workflow](references/repair-workflow.md) for shared changes, batches and recovery. Review `verse.editImpact` before applying list, section or shared style changes. Pass the reviewed `confirmation` as `confirmImpact` only if the authorized scope covers all affected objects.

Use `edit` with the source version, preconditions, native SDK operations and postconditions. Preview a file edit without `output`, then save to a new path. Reopen that file and check both intended changes and protected neighbors. For a live document, verify the shared revision and use a host-exported snapshot for checks requiring a saved DOCX.

Use stable text anchors or SDK-returned targets. Do not construct mutation targets from guessed OOXML IDs. Prefer native operations such as `styles.paragraph.*`, `format.paragraph.*`, `lists.*`, `sections.*`, `tables.*`, `captions.*`, and `images.*`.

Resolve every text anchor from the same inspected version. Keep replacements disjoint and check the whole affected paragraph, not just a new word count. Use a fresh plan to target inserted text. Live writes are not rolled back on failure. Inspect `details.applied`, read the current revision and rebuild only outstanding changes; never replay the full plan with a bumped version.

Direct XML manipulation is a fallback for a capability that the SDK explicitly reports as unavailable. If used, document the missing capability, scope the change to the smallest package part, reopen the file, and rerun structural and exact acceptance. Never replace a native operation with XML parsing merely because raw XML is easier to access.

## Autonomous decision rules

- Inspect before mutating.
- Keep source versions and mutation receipts.
- Treat missing, partial, stale, or unresolved evidence as a reason to inspect again or return `unknown`, not as proof of compliance.
- Do not hide diagnostics from the caller.
- Avoid broad scans when a focused view answers the requirement.
- Reuse the document's observed styles, numbering definitions, anchors, and section topology.
- Generate a repair plan when the desired change is inferable. Ask for clarification only when the target or desired result cannot be inferred from the document and request.

## Validation

When changing the agent or this skill, check the affected files and validate the skill from the checkout.

```powershell
node --check apps/docx-agent/src/contracts.mjs
node --check apps/docx-agent/src/views.mjs
pnpm --filter @verse/docx-agent test
$codexRoot = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $HOME '.codex' }
python -X utf8 -B (Join-Path $codexRoot 'skills/.system/skill-creator/scripts/quick_validate.py') skills/verse-docx-autonomy
```

When a real DOCX is available, run the relevant acceptance command and retain the resulting evidence summary. Link the skill source and any generated report by absolute path in the handoff.
