# Acceptance rule reference

Use `verse.acceptance` with a JSON object containing `rules` and `includeEvidence`.
Each rule has an `id`, `kind`, `severity`, and `args` object. Rules are document-specific inputs supplied by the caller.

## Structured rules

- `requiredText` matches literal or regular-expression text patterns.
- `outline` checks heading order and level-aware outline items.
- `tableLabels`, `tableStructure`, and `emptyCells` inspect logical table coordinates and text.
- `paragraphFormat` compares direct or resolved paragraph properties.
- `numbering` and `citationCoverage` inspect reference numbering sets.
- `captions` checks labels, compound numbering, sequence continuity, and image coverage.
- `toc` checks TOC presence, entries, display pages, and target mappings.
- `crossReferences` and `fieldIntegrity` check targets, cached values, and field completeness.
- `imageAnchors` and `mediaAccessibility` inspect placement, captions, alt text, and page relationships.
- `layout` checks SDK-derived geometry and estimated pagination.
- `pagination` checks exact Microsoft Word pagination when the exact renderer is requested.
- `listIntegrity` checks list sequence IDs, marker paths, levels, types, counts, and selected list items.
- `sectionGeometry` checks section count, valid usable area, margins, and column settings.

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
