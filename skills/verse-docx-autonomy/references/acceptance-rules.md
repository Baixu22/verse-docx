# Acceptance rule reference

Use `verse.acceptance` with a JSON object containing `rules` and `includeEvidence`.
Give each rule a unique `id`, `kind`, optional `severity` and kind-specific `args`. Rules are caller-owned.
Ask `catalog` for `{"op":"verse.acceptance","param":"rules"}`, then e.g. `{"op":"verse.acceptance","param":"rules.tableLabels"}`.
Unknown keys, conflicting selectors, invalid bounds and malformed regular expressions are request errors. Supply rules before editing, not via receipt bindings. Never remove a rejected condition merely to get a pass.

## Choose the requirements

For a single rule set, send `rules` to `verse.acceptance`. Its `ok` requires every rule to pass. For distinct school, program and submission requirements, adapt `examples/thesis/school-a.profile.json` or `school-b.profile.json`. Record the source, edition, clause and applicable stages for each set of rules. Use the same rule ID for the same decision across sources so that `compileProfile` can detect conflicting requirements.

```powershell
node examples/thesis/verify-opening-report.mjs input.docx examples/thesis/school-a.profile.json profile.result.json
```

The verifier accepts a profile or a rule set. Choose a new output path for each run. Exit code 2 means the report was produced and `acceptance.ok` is false. For a profile, `verifyProfile` groups error rules under `required` and warnings or information under `advisory`. Inspect `conflicts` and `unresolved` before editing. An empty required set, missing result or disagreement between sources blocks approval.

## Structured rules

- `requiredText` counts non-overlapping literal or Unicode regex occurrences per block. Use `unit:"blocks"` on a pattern to count matching blocks. Regex matches must consume text. Use `scope:"extracted"` for SDK body text. An unscoped zero-count exclusion cannot prove absence throughout the document.
- For blind review, use `scope:"document"` and omit `regions` to scan saved DOCX XML, including headers, footers, notes, comments, properties and identity attributes. Check `coverage.scanned` and `coverage.missing`. Missing evidence leaves absence unknown. Select `regions` only for a narrower question. Review images and embedded documents separately when required. Keep the signed and anonymous versions separate.
- `abstract` uses a unique heading and the keyword label to delimit the abstract. Set the length unit, separator and keyword count range from the selected source.
- `outline.order` accepts `any` (default), `subsequence` (allow intervening titles) or `exact` (the entire outline). Each item consumes one heading, optionally at a specified level. Legacy `exactOrder:true` means exact, not subsequence.
- `counts` requires an SDK count field and at least one of `expect`, `min`, `max`. An unavailable SDK count is unknown.
- Table ordinals, rows and columns are zero-based. `tableLabels` accepts a shared `tableOrdinal` or per-label ordinals, never conflicting scopes. Non-empty is not proof of a correct name; assert a known value using `value` or `tableStructure.items[].cells[].text`.
- `emptyCells` limits blank cells. For `dateOrder` specify `tableOrdinal` and optionally `column`. Each row must have exactly one valid Chinese year/month/day date in scope, in nondecreasing order. Use zero-based, inclusive `startRow` and `endRow` to exclude header or footer rows explicitly.
- In `paragraphFormat.items`, `text`, `styleId`, `type` and `where` select candidates **before** counting. Use `properties` to assert every candidate's format, e.g. `{"text":"摘要","properties":{"direct.alignment":"center"}}`. Filtering first for centered text can hide violations.
- `numbering` checks a sequence in the body or bibliography. `citationCoverage` compares citations to entries using `style:"numeric"` or `style:"authorYear"`. In author-year mode, custom patterns capture the surname in group 1 and year in group 2. Review unparsed entries and unresolved native fields before accepting coverage.
- `captions` checks labels, compound numbering, sequence continuity and optional image coverage. To verify a stored continuation label such as 续表1, use `{"exact":false,"items":[{"prefix":"续表","start":1,"end":1,"contiguous":true}]}`. Verify the corresponding table's stored header rows separately with `tableStructure.items`, e.g. `{"tableOrdinal":0,"repeatHeaderRows":[0]}`. Printed page placement needs separate Word evidence.
- `equations` checks stored OMML equation count, paragraph alignment and numbering in the equation paragraph or the following paragraph. Use `requireNumbered:true` with `numberPattern` for a specified label format.
- `toc` checks TOC presence, entries, display pages, and target mappings.
- `crossReferences` and `fieldIntegrity` check targets, cached values, and field completeness.
- Acceptance uses complete SDK inventories before applying preview limits. Missing pages or unavailable sources are unknown, not zero. In `verse.fields`, `coverage.projected` counts story projections. `distinctCandidates` is not a certified field count: overlapping text-box projections require review before field-based acceptance can pass.
- `imageAnchors` and `mediaAccessibility` inspect placement, captions, alt text, and page relationships.
- `layout` checks SDK-derived geometry and estimated pagination.
- `pagination` checks exact Microsoft Word pagination when the exact renderer is requested.
- `listIntegrity` checks list sequence IDs, marker paths, levels, types, counts, and selected list items.
- `sectionGeometry` compares margins and column gaps in inches with a half-twip storage tolerance (0.5/1440 inch), not a policy allowance. Column counts and booleans are exact. Missing properties are unknown, not zero or a definite mismatch. A proven violation still fails.
- `typography` and `runningStories` read the saved DOCX, not an in-memory projection. Verify East Asian and Latin font properties separately, give line spacing in its OOXML unit (twips for fixed/minimum, 240ths of a line for auto), and distinguish twip indents from hundredths of a character. Unresolved theme fonts stay unknown. Select headers/footers by zero-based section plus `default`, `first` or `even`; distinguish enabled variants, link mode and page-number restart. Stored definitions do not prove what a printed page shows.

## Example

```json
{
  "rules": [
    {
      "id": "numbered-list",
      "kind": "listIntegrity",
      "args": {
        "minItems": 3,
        "requireContiguousLevels": true,
        "items": [
          { "text": "研究目标", "level": 0, "kind": "ordered" }
        ]
      }
    },
    {
      "id": "page-geometry",
      "kind": "sectionGeometry",
      "args": {
        "minSections": 1,
        "requireValidGeometry": true,
        "margins": [
          { "sectionIndex": 0, "left": 1.0, "right": 1.0 }
        ]
      }
    }
  ],
  "includeEvidence": true
}
```

Treat `unknown` as an evidence state. It can result from unavailable Word COM, an unsupported SDK capability, incomplete projection, or a missing target inventory. Do not turn it into `passed` by weakening the rule silently.
