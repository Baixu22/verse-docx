---
name: verse-docx-autonomy
description: Use the repository's structured DOCX agent to inspect, quantify, accept, and safely repair Word documents with native SDK operations and optional exact Word pagination. Apply when a DOCX task needs fine-grained evidence, template-independent validation, or autonomous edits.
metadata:
  short-description: Structured DOCX acceptance and native repair
---

# Verse DOCX Autonomy

Use this skill for DOCX inspection, acceptance, and repair in this repository. The workflow is template-independent. Infer document structure from evidence and caller-provided rules instead of assuming a university format, fixed heading names, or fixed fonts.

## Entry points

Run commands from the repository root.

- CLI: `node apps/docx-agent/cli.mjs`
- Node API: `apps/docx-agent/src/index.mjs`
- Acceptance examples: `examples/thesis/`
- Detailed rule shapes: [references/acceptance-rules.md](references/acceptance-rules.md)
- Repair and exact-pagination workflow: [references/repair-workflow.md](references/repair-workflow.md)

Use the shipped agent views before lower-level SDK calls. They normalize document evidence for an agent and remove irrelevant raw package details.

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

Acceptance rules are caller-owned JSON. Do not encode a particular school template into the skill or into a new rule.

Use `verse.acceptance` for pass, fail, and unknown results. Preserve the distinction.

- `passed` means the evidence satisfies the supplied condition.
- `failed` means sufficient evidence exists and the condition is not satisfied.
- `unknown` means the requested evidence or host capability is unavailable.

Use existing rules when applicable and add focused rules when the document requirement is new. Current fine-grained rules include `paragraphFormat`, `tableStructure`, `fieldIntegrity`, `mediaAccessibility`, `citationCoverage`, `listIntegrity`, and `sectionGeometry`.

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

Review the generated steps and evidence before applying them. Use the `edit` tool with a source version, preconditions, native SDK operations, and postconditions. Reopen the saved DOCX and run the same acceptance checks after saving.

Use stable text anchors or SDK-returned targets. Do not construct mutation targets from guessed OOXML IDs. Prefer native operations such as `styles.paragraph.*`, `format.paragraph.*`, `lists.*`, `sections.*`, `tables.*`, `captions.*`, and `images.*`.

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

After changing the agent or the skill, run:

```powershell
node --check apps/docx-agent/src/contracts.mjs
node --check apps/docx-agent/src/views.mjs
pnpm --filter @verse/docx-agent test
python -X utf8 -B C:/Users/27933/.codex/skills/.system/skill-creator/scripts/quick_validate.py skills/verse-docx-autonomy
```

When a real DOCX is available, run the relevant acceptance command and retain the resulting evidence summary. Link the skill source and any generated report by absolute path in the handoff.
