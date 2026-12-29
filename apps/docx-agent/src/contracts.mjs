import { splitArgs } from './section-contracts.mjs';
import { z } from 'zod';
import { acceptanceRules } from './acceptance-contracts.mjs';
import { thesisPlanSchema } from './thesis-plan.mjs';
import { submissionSchema } from './profile.mjs';

const id = z.string().min(1);
const index = z.int().nonnegative();
const object = z.record(z.string(), z.unknown());
const pagination = { offset: index.default(0), limit: z.int().min(1).max(100).default(10) };
const digest = z.string().regex(/^[0-9a-f]{64}$/);
const rendering = {
  engine: z.enum(['word', 'libreoffice', 'pdf']).optional().describe('Default Word. Local CLI accepts pdf.path instead of pdf.data.'),
  pdf: z.strictObject({ sourceSha256: digest, sha256: digest, data: id }).optional(),
};
const validEngine = (v) => (v.engine === 'pdf') === !!v.pdf;
const scope = { in: object.optional().describe('SDK story locator. Defaults to body.') };
const anchor = z.strictObject({
  text: id,
  blockId: id.optional(),
  start: index.optional(),
  ...scope,
});
const query = {
  op: id.describe('Exact name from catalog, without doc.'),
  args: object.default({}),
  path: id.optional().describe('Dot path into the full result. Use numeric indices or * for every array element.'),
};
const check = (extras = {}) =>
  z
    .strictObject({
      ...query,
      ...extras,
      id: id.optional(),
      expect: z.unknown().optional().describe('A literal expected value. Use either expect or expectFrom.'),
      expectFrom: z.strictObject(query).optional().describe('Compare with another observation in this same revision.'),
      compare: z
        .enum(['eq', 'contains', 'gte', 'lte', 'every'])
        .default('eq')
        .describe('every checks a complete nonempty array, following pages of verse views from offset zero.'),
      tolerance: z.number().nonnegative().optional().describe('Absolute tolerance for numeric eq or every.'),
    })
    .refine(
      (v) => (v.expect !== undefined) !== (v.expectFrom !== undefined),
      'Specify exactly one of expect and expectFrom.',
    );
const checks = z.array(check()).min(1).max(100);
const bind = z
  .record(id, z.string().regex(/^\d+\..+/))
  .optional()
  .describe('Fill an argument from an earlier SDK receipt, e.g. {"nodeId":"0.table.nodeId"}. Steps are zero-based.');
const onNoop = z.enum(['skip', 'fail']).optional().describe('Defaults to skip for set* operations, fail otherwise. Only SDK NO_OP with unchanged revision can be skipped.');
const step = z.strictObject({
  onNoop,
  op: id,
  args: object.default({}),
  bind,
  anchor: anchor.optional().describe('Select one exact match in the input version; recheck its position and context before use.'),
});

const formatScope = {
  ...scope,
  ...pagination,
  styleId: id.optional(),
  blockId: id.optional(),
  keys: z.array(id).min(1).default(['fontFamily', 'fontSizePt', 'bold', 'italic']),
};
const repairPlan = z.strictObject({
  styleId: id.optional(),
  blockId: id.optional(),
  in: object.optional(),
  where: object.optional(),
  keys: z.array(id).min(1).optional(),
  inline: object.describe('Inline format properties passed to format.apply. Set a property to null to clear it.'),
  offset: index.default(0),
  limit: z.int().min(1).max(100).default(100),
});
const paragraphPatch = z.strictObject({
  styleId: id.optional(),
  alignment: z.enum(['left', 'center', 'right', 'justify', 'distribute']).optional(),
  indentation: object.optional(),
  spacing: object.optional(),
  keep: object.optional(),
  flow: object.optional(),
  outlineLevel: z.int().min(0).max(9).nullable().optional(),
});
const paragraphRepairPlan = z.strictObject({
  previousSignature: id.optional(),
  text: id.optional(),
  regex: z.boolean().default(false),
  styleId: id.optional(),
  type: z.enum(['paragraph', 'heading']).optional(),
  tableOrdinal: index.optional(),
  where: object.optional(),
  patch: paragraphPatch,
  offset: index.default(0),
  limit: z.int().min(1).max(100).default(100),
});
const mediaRepairPlan = z.strictObject({
  exact: z.boolean().default(false),
  onlyMissing: z.boolean().default(true),
  altFrom: z.enum(['caption', 'provided']).default('caption'),
  descriptions: z.record(z.string(), id).optional(),
  offset: index.default(0),
  limit: z.int().min(1).max(100).default(100),
});
const captionRepairPlan = z.strictObject({
  label: id.optional(),
  text: id.optional(),
  regex: z.boolean().default(false),
  where: object.optional(),
  patch: z.strictObject({ text: id }),
  offset: index.default(0),
  limit: z.int().min(1).max(100).default(100),
});
const tocRepairPlan = z.strictObject({
  mode: z.enum(['all', 'pageNumbers']).default('all'),
  tableOrdinal: index.optional(),
  offset: index.default(0),
  limit: z.int().min(1).max(100).default(100),
});
const listRepairPlan = z.strictObject({
  listId: id.optional(),
  text: id.optional(),
  regex: z.boolean().default(false),
  kind: z.enum(['ordered', 'bullet']).optional(),
  level: z.int().min(0).max(8).optional(),
  where: object.optional(),
  patch: z.strictObject({
    level: z.int().min(0).max(8).optional(),
    kind: z.enum(['ordered', 'bullet']).optional(),
    value: z.int().positive().nullable().optional(),
  }),
  offset: index.default(0),
  limit: z.int().min(1).max(100).default(100),
});
const sectionRepairPlan = z.strictObject({
  sectionIndex: index.optional(),
  where: object.optional(),
  patch: z.strictObject({
    margins: z.strictObject({
      top: z.number().optional(),
      right: z.number().optional(),
      bottom: z.number().optional(),
      left: z.number().optional(),
      gutter: z.number().optional(),
    }).optional(),
    columns: z.strictObject({
      count: z.int().positive().optional(),
      gap: z.number().nonnegative().optional(),
      equalWidth: z.boolean().optional(),
    }).optional(),
  }),
  offset: index.default(0),
  limit: z.int().min(1).max(100).default(100),
});
const editSteps = z.array(step).min(1).max(100);
export const views = {
  'sections.splitDocument': [
    'Export a heading section, including tables, or the remainder as DOCX data. Local CLI accepts output and version.',
    splitArgs,
  ],
  'verse.editImpact': [
    'Inspect shared scope before editing. Review affected sequences, sections and style consumers before confirming.',
    z.strictObject({ steps: editSteps }),
  ],
  'verse.overview': ['Counts and paged outline without document paths or capabilities.', z.strictObject(pagination)],
  'verse.paragraph': [
    'Inspect a body paragraph or heading by blockId, including table paragraphs. Returns paragraph properties and the referenced style without inline text.',
    z.strictObject({ blockId: id }),
  ],
  'verse.style': [
    'Style definition, resolved properties and inheritance sources. Use styles.getCatalog for IDs.',
    z.strictObject({
      id,
      type: z.enum(['paragraph', 'character', 'table']).default('paragraph'),
    }),
  ],
  'verse.find': [
    'Case-sensitive text search with reusable anchors, context and optional run-level styles.',
    z.strictObject({
      ...scope,
      ...pagination,
      text: id,
      blockId: id.optional(),
      regex: z.boolean().default(false),
      runs: z.boolean().default(false),
      context: z.int().min(0).max(160).default(36),
    }),
  ],
  'verse.format': [
    'Resolve one anchor. Read direct and effective properties separately, including mixed and unset states.',
    anchor.extend({
      keys: z.array(id).min(1).optional(),
    }),
  ],
  'verse.profile': [
    'Group text runs by paragraph style and effective formatting. Includes missing data and example locations.',
    z.strictObject(formatScope),
  ],
  'verse.ranges': [
    'Find exact ranges by effective properties. Use where with a profile row’s values. Request anchors to include matched text for edits.',
    z.strictObject({
      ...formatScope,
      where: object.optional(),
      anchors: z.boolean().default(false),
    }),
  ],
  'verse.table': [
    'Select a table by nodeId. Read logical cell coordinates, spans, paragraph IDs and text. Zero-based.',
    z.strictObject({
      ...pagination,
      nodeId: id,
      row: index.optional(),
      column: index.optional(),
    }),
  ],
  'verse.references': [
    'Check REF, PAGEREF and NOTEREF targets. Separate cached results from discovery text.',
    z.strictObject(pagination),
  ],
  'verse.layout': [
    'Quantify section geometry and resolved flow metrics without assuming a template. Estimated line and page values are explicitly marked as estimates.',
    z.strictObject({ ...pagination, includeBlocks: z.boolean().default(false) }),
  ],
  'verse.render': [
    'Render with Word or LibreOffice, or inspect a hash-bound PDF. Unmapped paragraphs remain unverified.',
    z.strictObject({
      ...pagination,
      ...rendering,
      includeRawParagraphs: z.boolean().default(false),
      includeRawRelations: z.boolean().default(false),
      timeoutMs: z.int().min(1000).max(600000).default(180000),
    }).refine(validEngine, 'Supply pdf with engine pdf.'),
  ],
  'verse.relations': [
    'Build a compact graph of document relationships and report unresolved targets for fields, references, captions, contents, citations, links and media.',
    z.strictObject({ ...pagination, kind: id.optional(), includeData: z.boolean().default(true) }),
  ],
  'verse.extractStyleProfile': [
    'Extract named paragraph and table properties and section settings from a saved reference DOCX. Local CLI can write profilePath and templatePath.',
    z.strictObject({ samples: z.record(id, z.strictObject({
      text: id.optional(), nodeId: id.optional(), styleId: id.optional(), tableOrdinal: index.optional(),
      occurrence: index.optional(), runIndex: index.optional(),
    }).refine((s) => s.tableOrdinal != null ? !s.text && !s.nodeId && !s.styleId && s.occurrence == null :
      !!(s.text || s.nodeId || s.styleId), 'Select a paragraph or tableOrdinal.')).refine((s) => Object.keys(s).length > 0) }),
  ],
  'verse.profileToRules': [
    'Compile stored profile samples and margins into fixed acceptance rules. Local CLI also accepts profilePath and rulesPath.',
    z.strictObject({ profile: object, includeKinds: z.array(z.enum(['typography', 'sectionGeometry'])).min(1).optional(),
      sectionMode: z.enum(['all', 'template']).optional().describe('Default all. For a generated blank template, map the final source section to section 0.'),
      targets: z.record(id, z.strictObject({ text: id.optional(), styleId: id.optional(), nodeIds: z.array(id).min(1).optional() })).optional() }),
  ],
  'verse.thesisPlan': [
    'Plan a blank thesis from supplied content. Submit before, steps, after with version to edit; for file edits append savedAfter to after. Verify pagination separately.',
    thesisPlanSchema,
  ],
  'verse.repairPlan': [
    'Generate anchored format.apply steps from caller-provided effective-format predicates. The plan is inspectable and does not mutate the document.',
    repairPlan,
  ],
  'verse.content': [
    'Flatten document blocks with stable IDs and nested-table coordinates. Filter by block type, table ordinal or text without losing the source location.',
    z.strictObject({
      ...pagination,
      type: z.enum(['all', 'paragraph', 'heading']).default('all'),
      tableOrdinal: index.optional(),
      text: id.optional(),
      regex: z.boolean().default(false),
      nonEmpty: z.boolean().default(false),
    }),
  ],
  'verse.paragraphs': [
    'Return a low-noise paragraph inventory with text, style, table coordinates and direct/resolved paragraph properties.',
    z.strictObject({
      ...pagination,
      text: id.optional(),
      regex: z.boolean().default(false),
      styleId: id.optional(),
      type: z.enum(['paragraph', 'heading']).optional(),
      tableOrdinal: index.optional(),
      nonEmpty: z.boolean().default(false),
      includeProperties: z.boolean().default(true),
      maxText: z.int().min(20).max(4000).default(400),
    }),
  ],
  'verse.fields': [
    'Return normalized field evidence including story, instruction, cached result, target and bookmark resolution.',
    z.strictObject({
      ...pagination,
      fieldType: id.optional(),
      story: id.optional(),
      target: id.optional(),
      requireTarget: z.boolean().default(false),
    }),
  ],
  'verse.media': [
    'Return normalized image evidence with accessibility properties, placement, anchor and optional exact page data.',
    z.strictObject({
      ...pagination, ...rendering,
      exact: z.boolean().default(false),
      includeData: z.boolean().default(true),
      timeoutMs: z.int().min(1000).max(600000).default(180000),
    }).refine(validEngine, 'Supply pdf with engine pdf.'),
  ],
  'verse.captions': [
    'Return normalized caption evidence with label, compound number text, paragraph location, image candidates and optional exact page data.',
    z.strictObject({
      ...pagination, ...rendering,
      label: id.optional(),
      exact: z.boolean().default(false),
      timeoutMs: z.int().min(1000).max(600000).default(180000),
    }).refine(validEngine, 'Supply pdf with engine pdf.'),
  ],
  'verse.toc': [
    'Return normalized table-of-contents entries and display configuration, using native SDK entries and optional rendered targets for fields or static hyperlinks.',
    z.strictObject({
      ...pagination,
      exact: z.boolean().default(false),
      ...rendering,
      includeEntries: z.boolean().default(true),
      timeoutMs: z.int().min(1000).max(600000).default(180000),
    }).refine(validEngine, 'Supply pdf with engine pdf.'),
  ],
  'verse.crossReferences': [
    'Return normalized REF, PAGEREF and NOTEREF evidence with bookmark resolution, cached values and optional exact page comparisons.',
    z.strictObject({
      ...pagination, ...rendering,
      types: z.array(id).default(['REF', 'PAGEREF', 'NOTEREF']),
      exact: z.boolean().default(false),
      timeoutMs: z.int().min(1000).max(600000).default(180000),
    }).refine(validEngine, 'Supply pdf with engine pdf.'),
  ],
  'verse.paragraphRepairPlan': [
    'Generate safe paragraph-level SDK steps from text, style and property predicates. The plan does not mutate the document.',
    paragraphRepairPlan,
  ],
  'verse.mediaRepairPlan': [
    'Generate images.setAltText steps from exact image-caption evidence or caller-provided descriptions.',
    mediaRepairPlan,
  ],
  'verse.captionRepairPlan': [
    'Generate anchored description replacement steps for matching captions without mutating the document.',
    captionRepairPlan,
  ],
  'verse.tocRepairPlan': [
    'Generate toc.update steps for matching tables of contents without mutating the document.',
    tocRepairPlan,
  ],
  'verse.lists': [
    'Return normalized list-item evidence with sequence IDs, nesting levels, markers, ordinal paths and optional numbering state.',
    z.strictObject({
      ...pagination,
      in: object.optional(),
      listId: id.optional(),
      text: id.optional(),
      regex: z.boolean().default(false),
      kind: z.enum(['ordered', 'bullet']).optional(),
      level: z.int().min(0).max(8).optional(),
      includeState: z.boolean().default(false),
    }),
  ],
  'verse.sections': [
    'Return normalized section geometry, margins, columns, paragraph range and header/footer references.',
    z.strictObject({
      ...pagination,
      sectionIndex: index.optional(),
    }),
  ],
  'verse.listRepairPlan': [
    'Generate native list mutation steps for matching list items without mutating the document.',
    listRepairPlan,
  ],
  'verse.sectionRepairPlan': [
    'Generate native section margin and column mutation steps without mutating the document.',
    sectionRepairPlan,
  ],
  'verse.tables': [
    'Enumerate logical tables, including nested tables, with row and column coverage, cell text, empty-cell counts and parent-table coordinates.',
    z.strictObject({
      ...pagination,
      tableOrdinal: index.optional(),
      includeCells: z.boolean().default(true),
      maxCellText: z.int().min(20).max(4000).default(600),
    }),
  ],
  'verse.acceptance': [
    'Check caller-defined DOCX rules. Use catalog with param rules.<kind> for strict args. Results: passed, failed or unknown.',
    z.strictObject({
      ...rendering,
      rules: acceptanceRules,
      includeEvidence: z.boolean().default(true),
      evidenceMode: z.enum(['failures', 'summary', 'full']).default('failures')
        .describe('Failures keeps all problem rows and two successful samples. Summary returns counts. Full keeps all rows.'),
      debug: z.boolean().default(false).describe('Include per-run property sources.'),
    }).refine(validEngine, 'Supply pdf with engine pdf.'),
  ],
  'verse.submissionCheck': [
    'Evaluate one delivery stage, required criteria, conflicting sources and pending manual review on the inspected version.',
    submissionSchema.extend(rendering).refine(validEngine, 'Supply pdf with engine pdf.'),
  ],
};

export const tools = {
  catalog: [
    'Discover operations by group, words or name. Get exact parameters with op, then nested constraints with param.',
    z.strictObject({
      ...pagination,
      search: id.optional(),
      mode: z.enum(['read', 'write']).optional(),
      op: id.optional(),
      ops: z.array(id).min(1).max(50).optional().describe('Describe multiple operations in order. path projects each schema.'),
      param: id.optional(),
      path: id.optional().describe('Project a nested field from a parameter or catalog response.'),
    }),
  ],
  read: [
    'Read a native operation or use the verse overview, search, formatting, layout, relation and repair-plan views.',
    z.strictObject({
      ...query,
      chunk: z.strictObject({ offset: index, length: z.int().min(1).max(1000).default(1000), version: id,
        digest: id.optional() }).optional().describe('Resume JSON text on a pinned version; echo digest after the first chunk.'),
      pick: z
        .array(id)
        .min(1)
        .optional()
        .describe('Keep only these fields on the selected object or each row of a selected array.'),
    }),
  ],
  audit: [
    'Check typed expectations against complete read results. Unknown evidence never passes. Use details for passing observations.',
    z.strictObject({
      checks,
      details: z.boolean().default(false),
    }),
  ],
  edit: [
    'Apply SDK operations or refresh TOC page numbers in a file. Supply observable postconditions. File mode previews unless output is set.',
    z.strictObject({
      version: id,
      steps: editSteps.optional(),
      onNoop,
      confirmImpact: z.string().regex(/^[a-f0-9]{64}$/).optional()
        .describe('Reviewed confirmation from verse.editImpact or a shared repair plan, for these exact steps.'),
      plan: repairPlan.optional().describe('Generate steps from the current document using verse.repairPlan.'),
      finalize: z.strictObject({ tocPageNumbers: z.literal(true), maxPasses: z.int().min(1).max(20).optional(),
        engine: z.enum(['word', 'libreoffice']).optional(),
        rebuild: z.strictObject({ title: id, maxLevel: z.int().min(1).max(9).optional(),
          includeBeforeTitle: z.boolean().optional().describe('Include outline headings before the TOC such as an abstract. Default true.'),
          tabPosition: z.int().positive().optional(), beforeHeading: id.optional() }).optional(),
      }).optional()
        .describe('File mode. Refresh fields or rebuild a static hyperlinked TOC on a private candidate.'),
      before: checks.optional(),
      after: z.array(check({ bind })).min(1).max(100),
      details: z.boolean().default(false).describe('Include observed postcondition values, even on success.'),
      output: id.optional().describe('New .docx filename. Never overwrite the source.'),
    }).refine(({ steps, plan, finalize }) => Boolean(steps) !== Boolean(plan) || (finalize && !steps && !plan),
      'Specify steps, a repair plan, or file finalization without SDK operations.')
      .refine(({ steps, plan, confirmImpact, after }) => steps || plan || (!confirmImpact && after.every((check) => !check.bind)),
        'Receipt bindings and impact confirmation require SDK operations.'),
  ],
};

export function fail(code, message, details) {
  throw Object.assign(new Error(message), { code, details });
}

export function problem(error) {
  const message =
    error instanceof z.ZodError
      ? error.issues
          .slice(0, 4)
          .map((i) => i.path.join('.') + ' ' + i.message)
          .join(', ')
      : error.message;
  const details = error.details?.schemaCommand ? { ...error.details } : error.details;
  if (details?.schemaCommand) delete details.schemaCommand;
  return { code: error.code ?? 'INVALID_REQUEST', message: String(message).slice(0, 1100), details };
}

export function page(items, { offset, limit }) {
  const next = offset + limit;
  return { total: items.length, items: items.slice(offset, next), next: next < items.length ? next : undefined };
}
