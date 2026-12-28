import { z } from 'zod';
import { richCell, formatProfile, runs } from './compose-contracts.mjs';
import { equationArgs } from './equation.mjs';

const text = z.string().trim().min(1).refine((value) => !/[\r\n\t]/u.test(value), 'Use a separate block per paragraph.')
  .refine((value) => !/\{\{[^{}]+\}\}|\b(?:TODO|TBD|FIXME)\b|^(?:XXX|待填(?:写)?|待补充|待完善)$|【待(?:填|补)[^】]*】/iu.test(value),
    'Resolve the draft placeholder before generating a plan.');
const level = z.int().min(1).max(6);
const abstract = z.strictObject({
  heading: text, text, keywordsLabel: text.describe('Include the desired punctuation, e.g. 关键词： or Keywords:.'),
  separator: z.enum([';', '；', ',', '，', '、']),
  keywords: z.array(text.refine((v) => !/[,，;；、]/u.test(v), 'Supply each keyword separately.')).min(1),
});
const format = { styleId: text.optional(), formatProfile: formatProfile.optional() };
// Validate the visible text as a whole so a placeholder cannot straddle styled runs.
const draftRuns = runs.refine((items) => {
  const value = items.map((r) => r.text ?? '\uFFFC').join('');
  return text.safeParse(value).success;
}, 'Resolve empty text and placeholders in the draft runs.');
const block = z.discriminatedUnion('kind', [
  z.strictObject({ kind: z.literal('paragraph'), text: text.optional(), runs: draftRuns.optional(), superscriptCitations: z.boolean().optional(), ...format })
    .refine((v) => Boolean(v.text) !== Boolean(v.runs), 'Supply text or runs.'),
  z.strictObject({ kind: z.literal('equation'), ...format, args: equationArgs.refine(
    (args) => !args.inline && !args.target && !args.placement, 'Use an appended display equation in the draft.',
  ) }),
  z.strictObject({
    kind: z.literal('figure'), caption: text, alt: text,
    src: z.string().regex(/^data:image\/(?:png|jpeg|gif);base64,[a-z0-9+/]+=*$/i, 'Supply a base64 PNG, JPEG or GIF.'),
  }),
  z.strictObject({
    kind: z.literal('table'), caption: text, ...format, repeatHeader: z.boolean().optional(), threeLine: z.boolean().optional(),
    cells: z.array(z.array(z.union([text, richCell.extend({ runs: draftRuns })])).min(1)).min(1).superRefine((rows, ctx) => {
      rows.forEach((row, i) => {
        if (row.length !== rows[0].length) ctx.addIssue({ code: 'custom', path: [i], message: 'Unequal table row widths.' });
      });
    }),
  }),
]);
const sections = z.array(z.strictObject({ heading: text, ...format, level: level.default(1), blocks: z.array(block).min(1) }))
  .min(1).superRefine((rows, ctx) => {
    rows.forEach((row, i) => {
      if (row.level > (rows[i - 1]?.level ?? 0) + 1)
        ctx.addIssue({ code: 'custom', path: [i, 'level'], message: 'Start at level 1 and do not skip heading levels.' });
    });
  });

export const thesisPlanSchema = z.strictObject({
  title: text,
  superscriptCitations: z.boolean().optional(),
  abstracts: z.array(abstract).min(1),
  toc: z.strictObject({ title: text.optional(), depth: level.default(3) }).optional(),
  sections,
  references: z.strictObject({ heading: text, entries: z.array(text).min(1) }).optional(),
  backMatter: sections.optional(),
});

// 目录要等所有标题落地后再生成。插入位置只取本批第一节的回执，不能按标题文本猜测。
export const tocArgs = z.strictObject({ beforeHeading: z.string().min(1), depth: level });

export async function insertToc(doc, { expectedRevision, ...input }) {
  const { beforeHeading, depth } = tocArgs.parse(input);
  const at = { kind: 'before', target: { kind: 'block', nodeType: 'heading', nodeId: beforeHeading } };
  const config = { outlineLevels: { from: 1, to: depth }, hyperlinks: true };
  try {
    return await doc.create.tableOfContents({ expectedRevision, at, config });
  } catch (error) {
    // SDK 2.26 在部分上下文不支持复合目录；改用相同层级的 Word 目录域，要求立即重建缓存。
    if (error.details?.failure?.code !== 'INVALID_CONTEXT' || !error.message.includes('unsupported-context')) throw error;
  }
  const created = await doc.create.paragraph({ expectedRevision, at });
  if (!created.success || !created.paragraph) return created;
  const blockId = created.paragraph.nodeId;
  try {
    return await doc.fields.insert({ mode: 'raw', expectedRevision: String(created.evaluatedRevision),
      at: { kind: 'text', segments: [{ blockId, range: { start: 0, end: 0 } }] },
      instruction: String.raw`TOC \o "1-${depth}" \h`, updatePolicy: 'rebuild' });
  } catch (error) {
    throw Object.assign(error, { details: { ...error.details, partialToc: created.paragraph } });
  }
}

export function compileThesisPlan(input) {
  const { title, abstracts, toc, sections, references, backMatter, superscriptCitations } = thesisPlanSchema.parse(input);
  const steps = [], headings = [], paragraphs = [], tables = [], alts = [], headerTables = [], equations = [];
  const draft = [];
  let inlineCount = 0;
  function paragraph(text) {
    draft.push({ kind: 'paragraph', text });
  }
  function heading(text, level = 1, format = {}) {
    headings.push({ text, level });
    draft.push({ kind: 'heading', text, level, ...format });
  }
  function section({ heading: title, level, blocks, ...format }) {
    heading(title, level, format);
    for (const item of blocks) {
      if (item.kind === 'table') paragraph(item.caption);
      draft.push(item);
      if (item.kind === 'figure') paragraph(item.caption);
    }
  }

  paragraph(title);
  for (const { heading: label, text, keywordsLabel, keywords, separator } of abstracts) {
    heading(label);
    paragraph(text);
    paragraph(keywordsLabel + (keywordsLabel.endsWith(':') ? ' ' : '') + keywords.join(separator));
  }
  if (toc?.title) paragraph(toc.title);
  const firstSection = draft.length;
  sections.forEach(section);
  if (references) {
    heading(references.heading);
    for (const text of references.entries) draft.push({ kind: 'paragraph', text, superscriptCitations: false });
  }
  backMatter?.forEach(section);

  // Keep small plain drafts addressable. Batch large or formatted drafts around images and the TOC anchor.
  const estimate = draft.reduce((n, b) => n + 1 + (b.cells ? b.cells.flat().length + Number(!!b.repeatHeader) : 0), Number(!!toc));
  const batch = estimate > 100 || superscriptCitations || draft.some((b) =>
    b.styleId || b.formatProfile || b.runs || b.superscriptCitations || b.threeLine || b.cells?.some((r) => r.some((c) => c.runs)));
  const add = (op, args, bind) => steps.push({ op, args, ...(bind && { bind }) });
  let pending = [], tocTarget;
  function flush() {
    if (pending.length) add('verse.compose', { blocks: pending, ...(superscriptCitations && { superscriptCitations }) });
    pending = [];
  }
  for (const [index, item] of draft.entries()) {
    const { kind, caption, ...args } = item;
    if (kind === 'paragraph') {
      if (item.text) paragraphs.push(item.text);
      for (const r of item.runs ?? []) {
        if (r.text) { if (r.text.trim()) paragraphs.push(r.text.trim()); }
        else inlineCount++;
      }
    }
    if (kind === 'equation') equations.push(item.args);
    if (kind === 'figure') {
      flush();
      add('create.image', { src: item.src, alt: item.alt });
      alts.push(item.alt);
      continue;
    }
    if (kind === 'table') {
      const tableOrdinal = tables.length;
      const size = { rows: item.cells.length, columns: item.cells[0].length };
      const bind = { nodeId: steps.length + '.table.nodeId' };
      if (!batch) add('create.table', size);
      const cells = [];
      for (const [row, values] of item.cells.entries()) for (const [column, value] of values.entries()) {
        const math = value.runs?.filter((r) => !r.text).length ?? 0;
        inlineCount += math;
        const text = value.runs ? value.runs.map((r) => r.text ?? '').join('').trim() : value;
        if (!batch) add('tables.setCellText', { rowIndex: row, columnIndex: column, text }, bind);
        cells.push({ row, column, ...(!math && { text }) });
      }
      if (item.repeatHeader ?? item.threeLine) {
        if (!batch) add('tables.setRowOptions', { rowIndex: 0, repeatHeader: true, allowBreakAcrossPages: false }, bind);
        headerTables.push({ tableOrdinal, repeatHeaderRows: [0] });
      }
      tables.push({ tableOrdinal, ...size, cells });
      if (!batch) continue;
    }
    if (toc && index === firstSection) {
      flush();
      tocTarget = steps.length + '.heading.nodeId';
      if (item.formatProfile || item.styleId) add('verse.compose', { blocks: [item] });
      else add('create.heading', args);
    } else if (batch) pending.push({ kind, ...args });
    else if (kind === 'equation') add('verse.insertEquation', item.args);
    else if (kind === 'paragraph') add('create.paragraph', { text: item.text });
    else add('create.heading', args);
  }
  flush();
  if (toc) add('verse.insertToc', { depth: toc.depth }, { beforeHeading: tocTarget });
  if (steps.length > 100) throw new z.ZodError([{
    code: 'custom', path: ['sections'], message: 'More than 100 edit steps after batching. Split the image-heavy draft.',
  }]);

  const before = ['characters', 'paragraphs', 'headings', 'tables', 'images', 'comments', 'trackedChanges', 'sdtFields', 'lists']
    .map((field) => ({ op: 'verse.overview', path: 'counts.' + field, expect: field === 'paragraphs' ? 1 : 0 }));
  before.push({ op: 'verse.toc', path: 'total', expect: 0 });
  // 活文档只验证结构。页码和保存后的重复表头标志需要从导出件核验。
  const rules = [
    { id: 'outline', kind: 'outline', args: { items: headings, order: 'exact' } },
    { id: 'content', kind: 'requiredText', args: { patterns: paragraphs } },
  ];
  if (tables.length) rules.push({ id: 'tables', kind: 'tableStructure', args: { items: tables } });
  const after = [{ op: 'verse.acceptance', args: { rules }, path: 'ok', expect: true }];
  if (alts.length) after.push({ op: 'verse.media', path: 'items.*.alt', expect: alts });
  if (toc) {
    after.push({ op: 'verse.toc', path: 'total', expect: 1 });
    after.push({ op: 'verse.toc', path: 'items.0.entryCount', expect: headings.filter((h) => h.level <= toc.depth).length });
  }
  const packageRules = [];
  if (headerTables.length) packageRules.push({ id: 'repeat-headers', kind: 'tableStructure', args: { items: headerTables } });
  if (equations.length || inlineCount) {
    const alignments = new Set(equations.map(({ alignment = 'center' }) => alignment));
    packageRules.push({ id: 'native-equations', kind: 'equations', args: {
      min: equations.length + inlineCount, max: equations.length + inlineCount,
      requireNumbered: !inlineCount && equations.every(({ number }) => number !== undefined),
      ...(!inlineCount && alignments.size === 1 && { alignment: [...alignments][0] }),
    } });
  }
  const savedAfter = packageRules.length
    ? [{ op: 'verse.acceptance', args: { rules: packageRules }, path: 'ok', expect: true }]
    : [];
  return { before, steps, after, savedAfter };
}
