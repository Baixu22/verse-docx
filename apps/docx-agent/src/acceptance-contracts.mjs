import { z } from 'zod';

const text = z.string().min(1);
const index = z.int().nonnegative();
const positive = z.int().positive();
const flag = z.boolean().optional();
const many = (item) => z.array(item).min(1);
const shorthand = (item) => many(z.union([text, item]));
const bounds = { min: index.optional(), max: index.optional() };
const within = (min = 0, max = Infinity, value = min) => min <= value && value <= max;
const validBounds = ({ min, max, expect }) => within(min, max, expect);
const validCount = ({ min = 1, max }) => within(min, max);
const oneOf = (a, b) => (args) => (args[a] !== undefined) !== (args[b] !== undefined);
const regex = text.refine((pattern) => {
  try {
    new RegExp(pattern, 'u');
    return true;
  } catch {
    return false;
  }
}, 'Invalid Unicode regular expression.');
const validPattern = (item) => !item.regex || regex.safeParse(item.text).success;
const patterns = shorthand(z.strictObject({
  text, regex: flag, ...bounds,
  unit: z.enum(['occurrences', 'blocks']).optional().describe('Default: non-overlapping occurrences within each block.'),
})
  .refine(validPattern, 'Invalid regular expression.')
  .refine(validCount, 'Invalid count range (min defaults to 1).'));
const headings = shorthand(z.strictObject({ text, level: index.max(9).optional() }));
const labels = shorthand(z.strictObject({
  label: text, tableOrdinal: index.optional(), value: z.string().optional(), valueNonEmpty: flag,
  valueRegex: regex.optional(),
}));
const sequence = { start: index.optional(), end: index.optional(), contiguous: flag };
const validSequence = ({ start = 1, end }) => within(start, end);
const pageTarget = z.strictObject({ nodeId: text.optional(), text: text.optional(), page: positive.optional() })
  .refine(oneOf('nodeId', 'text'), 'Specify either nodeId or text.');
const images = {
  minImages: index.optional(), kinds: many(z.enum(['inline', 'floating'])).optional(),
  requireCaption: flag, requireSamePage: flag, requireCaptionBelow: flag,
};
const fieldTypes = many(text).optional();
const list = { level: index.max(8).optional(), kind: z.enum(['ordered', 'bullet']).optional() };
const match = z.enum(['equals', 'startsWith', 'includes']).optional();
const alignment = z.enum(['left', 'center', 'right', 'both', 'justify', 'distribute', 'start', 'end']).optional();
const paragraphKeys = ['alignment', 'line', 'spacing', 'spacing.before', 'spacing.after', 'spacing.line', 'spacing.lineRule',
  'spacing.beforeAutoSpacing', 'spacing.afterAutoSpacing', 'indentation', 'indentation.left', 'indentation.right',
  'indentation.firstLine', 'indentation.hanging', 'indentation.firstLineChars', 'keepWithNext', 'keepLines',
  'keepLinesTogether', 'pageBreakBefore', 'widowControl', 'outlineLevel', 'contextualSpacing', 'tabs',
  'borders', 'shading', 'numbering', 'direction', 'styleId'];
const fields = ['type', 'styleId', 'kind', 'text', 'nodeId', 'sourceIndex', 'headingLevel', 'level',
  'tableContext.tableOrdinal', 'tableContext.columnIndex', 'tableContext.rowIndex'];
const paths = 'Use ' + fields.join(', ') + ' or direct., resolved., styleProperties., defaults. followed by ' +
  paragraphKeys.join(', ') + '. SDK spacing.before/after in points, auto line in multiples.';
const properties = z.record(text, z.unknown()).superRefine((v, ctx) => {
  if (!Object.keys(v).length) ctx.addIssue({ code: 'custom', message: 'Expected property paths.' });
  for (const key of Object.keys(v)) {
    const [prefix, ...rest] = key.split('.');
    if (fields.includes(key) || (['direct', 'resolved', 'styleProperties', 'defaults'].includes(prefix) &&
      paragraphKeys.includes(rest.join('.')))) continue;
    ctx.addIssue({ code: 'custom', path: [key], message: paths });
  }
});
const paragraph = z.strictObject({
  text: text.optional(), regex: flag, match: match.describe('Default includes. Use equals for a trimmed exact title.'), styleId: text.optional(), type: z.enum(['paragraph', 'heading']).optional(),
  where: properties.optional().describe('Filters before counting. ' + paths),
  properties: properties.optional().describe('Assert all selected paragraphs. ' + paths),
  ...bounds,
}).refine((v) => !v.match || (!!v.text && !v.regex), 'match requires literal text.').refine(validPattern, 'A regex requires valid pattern text.')
  .refine(validCount, 'Invalid count range (min defaults to 1).')
  .refine((item) => Object.keys(item).length > 0, 'Provide a selector, count or properties.')
  .refine((item) => item.styleId === undefined || item.where?.styleId === undefined, 'Specify styleId only once.');
const cell = z.strictObject({ row: index, column: index, text: z.string().optional(), valueRegex: regex.optional() });
const table = z.strictObject({
  tableOrdinal: index, rows: index.optional(), columns: index.optional(), minCells: index.optional(),
  maxEmptyCells: index.optional(), minCoverage: z.number().min(0).max(1).optional(), cells: many(cell).optional(),
  repeatHeaderRows: many(index).optional(),
});
const dimension = z.number().optional();
const sectionCheck = (shape) => many(z.strictObject({ sectionIndex: index, ...shape })
  .refine((item) => Object.keys(item).length > 1, 'Specify at least one section property.')).optional();

// This registry is shared by validation and per-kind catalog discovery. Keep selector aliases exclusive:
// providing two different sets must never silently discard one of them.
export const ruleArgs = {
  typography: z.strictObject({
    text: text.trim().min(1).optional(), styleId: text.optional(),
    nodeIds: many(text).optional().describe('Stored paragraph IDs (w14:paraId). Every requested ID must be found.'),
    match: z.enum(['equals', 'startsWith', 'includes']).optional().describe('Trim both strings. Default: equals.'),
    properties: z.strictObject({
      ascii: text.optional(), eastAsia: text.optional(), hAnsi: text.optional(),
      fontSizePt: z.number().positive().multipleOf(0.5).optional().describe('Word font size in points (w:sz is stored in half points).'),
      before: index.optional().describe('Twips.'), after: index.optional().describe('Twips.'), alignment, bold: flag,
      line: positive.optional().describe('auto: 240 per line (360 = 1.5 lines). exact/atLeast: twips (20 per pt).'),
      lineRule: z.enum(['auto', 'exact', 'atLeast']).optional(),
      firstLine: index.optional().describe('Twips. Mutually exclusive with firstLineChars.'),
      firstLineChars: index.optional().describe('Hundredths of a character (200 = 2 characters). Supersedes firstLine.'),
      left: z.int().optional().describe('Twips (20 per pt).'),
    }).refine((v) => Object.keys(v).length > 0, 'Specify typography properties.')
      .refine((v) => v.firstLine == null || v.firstLineChars == null, 'Choose firstLine or firstLineChars.'),
  }).refine((v) => !!(v.text || v.styleId || v.nodeIds) && (!v.match || !!v.text),
    'Select text, styleId or nodeIds. match requires text.'),
  runningStories: z.strictObject({ items: many(z.strictObject({ sectionIndex: index, area: z.enum(['header', 'footer']),
    variant: z.enum(['first', 'even', 'default']), first: flag, evenOdd: flag, restart: flag, start: index.optional(),
    format: text.optional(), linked: flag, active: flag, text: z.string().optional(), pageField: flag, linkMode: z.enum(['linked', 'own', 'inherited-default']).optional(),
    headerTwips: index.optional(), footerTwips: index.optional(), alignment, gutterTwips: index.optional(),
  }).refine((v) => Object.keys(v).length > 3, 'Specify story conditions.')) }),
  abstract: z.strictObject({
    heading: text, keywordsLabel: text, separator: z.enum([';', '；', ',', '，', '、']),
    unit: z.enum(['words', 'characters']).optional(), ...bounds, minKeywords: positive.optional(), maxKeywords: positive.optional(),
  }).refine((r) => validBounds(r) && within(r.minKeywords, r.maxKeywords), 'Invalid abstract or keyword range.'),
  requiredText: z.strictObject({
    patterns: patterns.optional(), items: patterns.optional(),
    scope: z.enum(['extracted', 'document']).optional()
      .describe('Document reads stored DOCX XML text and identity attributes from a versioned file.'),
    regions: many(z.enum(['body', 'headers', 'footers', 'notes', 'comments', 'properties', 'otherXml'])).optional(),
  }).refine((v) => !v.regions || v.scope === 'document', 'Regions require document scope.')
    .refine(oneOf('patterns', 'items'), 'Supply patterns or items, not both.'),
  blindReview: z.strictObject({
    identities: many(z.string().trim().min(1)).describe('Known literal identity markers, such as names, IDs and emails.'),
    placeholderPatterns: many(regex).optional().describe('Extra draft markers to exclude, expressed as Unicode regular expressions.'),
  }),
  outline: z.strictObject({
    items: headings.optional(), required: headings.optional(), exactOrder: flag,
    order: z.enum(['any', 'subsequence', 'exact']).optional().describe('Exact requires the entire outline, including duplicates.'),
  }).refine(oneOf('items', 'required'), 'Supply items or required, not both.')
    .refine((v) => v.exactOrder === undefined || v.order === undefined, 'Supply order or exactOrder, not both.'),
  tableLabels: z.strictObject({
    tableOrdinal: index.optional().describe('Zero-based scope for every label. Item scopes must agree.'),
    labels: labels.optional(), items: labels.optional(),
  }).refine(oneOf('labels', 'items'), 'Supply labels or items, not both.')
    .refine(({ tableOrdinal, labels, items }) => tableOrdinal === undefined || (labels ?? items ?? []).every(
      (item) => item.tableOrdinal === undefined || item.tableOrdinal === tableOrdinal,
    ), 'A label cannot override the rule tableOrdinal.'),
  numbering: z.strictObject({ scope: z.enum(['body', 'bibliography']).optional(), heading: text.optional(), pattern: regex.optional(), ...sequence }).refine(validSequence, 'Invalid numbering range.'),
  captions: z.strictObject({
    exact: flag,
    items: many(z.strictObject({ id: text.optional(), prefix: text, ...sequence, requireImages: flag })
      .refine(validSequence, 'Invalid caption range.')),
  }),
  layout: z.strictObject({ requireValidGeometry: flag, maxEstimatedPages: positive.optional(), allowOverflow: flag }),
  footerPageNumbers: z.strictObject({
    firstPage: positive.optional(), lastPage: positive.optional(), start: index.optional(), blankBefore: flag,
    bottomPt: z.number().positive().max(200).optional().describe('Height of footer search band in points. Default 60.'),
  }).refine(({ firstPage = 1, lastPage }) => within(firstPage, lastPage), 'Invalid page interval.'),
  pagination: z.strictObject({
    pageCount: positive.optional(), minPages: index.optional(), maxPages: positive.optional(),
    requireMappedBlocks: flag, pageOf: many(pageTarget).optional(),
  }).refine((v) => within(v.minPages, v.maxPages, v.pageCount), 'Invalid page range.'),
  paginationLayout: z.strictObject({
    tables: many(z.strictObject({ tableOrdinal: index, spansPages: flag, repeatHeaderWhenSplit: flag })
      .refine((r) => r.spansPages !== undefined || r.repeatHeaderWhenSplit === true, 'Specify a table constraint.')).optional(),
    sections: many(z.strictObject({ sectionIndex: index, startPage: positive.optional(), endPage: positive.optional() })
      .refine((r) => (r.startPage !== undefined || r.endPage !== undefined) && within(r.startPage, r.endPage), 'Specify a valid section page constraint.')).optional(),
  }).refine((r) => r.tables || r.sections, 'Specify tables or sections.'),
  toc: z.strictObject({
    required: flag, minEntries: index.optional(), verifyPageTargets: flag,
    entries: shorthand(z.strictObject({ text, page: positive.optional() })).optional(),
  }),
  crossReferences: z.strictObject({
    types: many(z.string().regex(/^(REF|PAGEREF|NOTEREF)$/i)).optional(),
    requireListed: flag, requireCached: flag, requirePageMatch: flag, requireAny: flag, maxUnresolved: index.optional(),
  }),
  imageAnchors: z.strictObject({ ...images, requireAnchored: flag }),
  counts: z.strictObject({
    field: z.enum(['words', 'characters', 'paragraphs', 'headings', 'tables', 'images', 'comments',
      'trackedChanges', 'sdtFields', 'lists', 'pages']),
    expect: index.optional(), ...bounds,
  })
    .refine((v) => v.expect !== undefined || v.min !== undefined || v.max !== undefined, 'Supply expect, min or max.')
    .refine(validBounds, 'Invalid count range.'),
  emptyCells: z.strictObject({ tableOrdinal: index.optional(), max: index.optional() }),
  dateOrder: z.strictObject({
    tableOrdinal: index, column: index.optional(), startRow: index.optional(), endRow: index.optional(),
  }).refine((v) => within(v.startRow, v.endRow), 'Invalid row range (zero-based, inclusive).'),
  paragraphFormat: z.strictObject({ items: shorthand(paragraph) }),
  tableShading: z.strictObject({ tableOrdinal: index }).describe('No direct table or cell shading.'),
  tableBorders: z.strictObject({ tableOrdinal: index, topPt: z.number().positive().optional(),
    bottomPt: z.number().positive().optional(), headerPt: z.number().positive().optional(),
    fontSizePt: z.number().positive().optional() }).describe('Three-line table. Defaults 1.5/1.5/0.75 pt and no vertical or internal lines.'),
  tableStructure: z.strictObject({ items: many(z.union([index, table])) }),
  equations: z.strictObject({
    min: index.optional(), max: index.optional(), requireNumbered: flag,
    numberPattern: regex.optional(), alignment: z.enum(['left', 'center', 'right', 'both']).optional(),
  }).refine(validBounds, 'Invalid equation count range.'),
  fieldIntegrity: z.strictObject({
    types: fieldTypes, fieldTypes, ...bounds, requireComplete: flag, requireCached: flag, requireListed: flag,
    maxUnresolved: index.optional(),
  }).refine((v) => !v.types || !v.fieldTypes, 'Specify only one of types and fieldTypes.')
    .refine(validBounds, 'Invalid field count range.'),
  mediaAccessibility: z.strictObject({ ...images, exact: flag, requireAlt: flag }),
  citationCoverage: z.strictObject({
    heading: text.optional().describe('Trimmed title. Default: 参考文献, optionally numbered.'),
    headingPattern: regex.optional().describe('Unicode regex applied to the trimmed heading instead of heading.'),
    excludePatterns: many(regex).optional().describe('Numeric style: skip matching bracketed strings such as ^\\[0,1\\]$.'),
    requireSuperscript: flag.describe('Verify superscript on every numeric citation in stored Word runs.'),
    targetPattern: regex.optional(), bibliographyPattern: regex.optional(),
    requireAllReferenced: flag.describe('Default true: every bibliography item must be cited.'),
    style: z.enum(['numeric', 'authorYear']).optional(),
    sourceEntries: many(z.strictObject({
      key: z.union([positive, z.string().trim().min(1)]), text: z.string().trim().min(1),
    })).optional().describe('Complete expected bibliography. Numeric key and text without [n], or surname|year and full author-year entry. Compares whitespace-normalized text, not authenticity.'),
    authorYearCitationPattern: regex.optional().describe('Author-year mode. Capture surname in group 1 and year in group 2.'),
    authorYearEntryPattern: regex.optional().describe('Author-year mode. Capture first-author surname in group 1 and year in group 2.'),
  }).refine((v) => !v.heading || !v.headingPattern, 'Choose heading or headingPattern.')
    .refine((v) => v.style !== 'authorYear' || (!v.requireSuperscript && !v.excludePatterns),
      'Superscript and bracket exclusions apply to numeric citations.')
    .refine(({ sourceEntries = [], style }) => {
      const keys = sourceEntries.map(({ key }) => typeof key === 'string' ? key.toLowerCase() : key);
      return new Set(keys).size === keys.length && keys.every((key) => style === 'authorYear'
        ? typeof key === 'string' && /^[^|]+\|[^|]+$/u.test(key) : typeof key === 'number');
    }, 'Provide unique source keys matching the selected style.'),
  listIntegrity: z.strictObject({
    listId: text.optional(), ...list, minItems: index.optional(), maxItems: index.optional(), requireContiguousLevels: flag,
    items: shorthand(z.strictObject({ text: text.optional(), regex: flag, ...list, marker: text.optional() })
      .refine(validPattern, 'A regex requires valid pattern text.')
      .refine((item) => Object.keys(item).some((k) => k !== 'regex'), 'Specify a list condition.')).optional(),
  }).refine((v) => within(v.minItems, v.maxItems), 'Invalid list count range.'),
  sectionGeometry: z.strictObject({
    sectionIndex: index.optional(), minSections: index.optional(), maxSections: index.optional(), requireValidGeometry: flag,
    pageWidth: z.number().positive().optional().describe('Width in inches for every selected section.'),
    pageHeight: z.number().positive().optional().describe('Height in inches for every selected section.'),
    margins: sectionCheck({ top: dimension, right: dimension, bottom: dimension, left: dimension, gutter: dimension })
      .describe('Inches; zero-based section index. Length comparisons allow half a twip of storage rounding.'),
    columns: sectionCheck({ count: positive.optional(), gap: z.number().nonnegative().optional(), equalWidth: flag }),
  }).refine((v) => within(v.minSections, v.maxSections), 'Invalid section count range.')
    .refine((v) => v.sectionIndex === undefined || [...(v.margins ?? []), ...(v.columns ?? [])].every(
      (check) => check.sectionIndex === v.sectionIndex,
    ), 'Section checks must be within the selected section.'),
};

const common = { id: text, severity: z.enum(['error', 'warning', 'info']).default('error') };
const rule = z.discriminatedUnion('kind', Object.entries(ruleArgs).map(([kind, args]) =>
  z.strictObject({ ...common, kind: z.literal(kind), args: args.prefault({}) }),
));
export const acceptanceRules = many(rule).max(100)
  .refine((rules) => new Set(rules.map(({ id }) => id)).size === rules.length, 'Duplicate acceptance rule id.');

// The entire discriminated union exceeds the default transport budget. Publish its index first.
export const ruleIndex = many(z.strictObject({
  ...common, kind: z.enum(Object.keys(ruleArgs)),
  args: z.object({}).loose().describe('Use catalog with param rules.<kind> for the strict args schema.'),
})).max(100);
