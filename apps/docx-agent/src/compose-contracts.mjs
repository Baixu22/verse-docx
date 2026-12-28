import { z } from 'zod';
import xml from 'xml-js';
import { equationArgs, namespaces } from './equation.mjs';
const id = z.string().min(1);
const content = id.refine((s) => !/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(s), 'Use one paragraph per block.');
export const escape = (s) => s.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
const run = z.union([
  z.strictObject({ text: content, bold: z.boolean().optional(), italic: z.boolean().optional(),
    script: z.enum(['superscript', 'subscript']).optional() }),
  z.strictObject({ latex: equationArgs.shape.latex, omml: equationArgs.shape.omml }).superRefine((args, ctx) => {
    const checked = equationArgs.safeParse({ ...args, inline: { blockId: 'cell', offset: 0 } });
    if (!checked.success) for (const issue of checked.error.issues) ctx.addIssue(issue);
  }),
]);
export const runs = z.array(run).min(1);
export const richCell = z.strictObject({ runs });
export const cell = z.union([z.string().refine((s) => !/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(s)), richCell]);

export function parseProperties(value, name) {
  if (!value) return;
  if (/<[!?]/u.test(value)) throw new Error('Unexpected XML declaration.');
  const { elements } = xml.xml2js(value);
  const root = elements?.[0];
  if (elements?.length !== 1 || root.name !== 'w:' + name) throw new Error('Expected w:' + name);
  function check(node) {
    if (node.type !== 'element' || !/^w:\w+$/u.test(node.name) ||
        /^w:(?:p|r|t|tbl|sectPr|.*Change|ins|del|sdt|drawing|object|fldSimple|hyperlink|altChunk)$/u.test(node.name) ||
        Object.keys(node.attributes ?? {}).some((key) => !/^w:\w+$/u.test(key) && !(key === 'xmlns:w' && node.attributes[key] === namespaces.w)))
      throw new Error('Only Word formatting properties are accepted.');
    node.elements?.forEach(check);
  }
  check(root);
  return root;
}
function props(name) {
  return id.max(65536).refine((v) => {
    try { parseProperties(v, name); return true; } catch { return false; }
  }, 'Expected standalone w:' + name + ' formatting properties.').optional();
}

export const formatProfile = z.strictObject({ pPr: props('pPr'), rPr: props('rPr'), tblPr: props('tblPr') });
const format = { styleId: id.optional(), formatProfile: formatProfile.optional() };
// These opt-in create variants use the same property validation as batch composition.
const at = z.strictObject({ kind: z.enum(['before', 'after']), target: equationArgs.shape.target.unwrap() }).optional();
export const formattedCreate = {
  'create.paragraph': z.strictObject({ ...format, at, text: content }),
  'create.heading': z.strictObject({ ...format, at, text: content, level: z.int().min(1).max(9) }),
  'create.table': z.strictObject({ ...format, at, rows: z.int().positive(), columns: z.int().positive().max(63) })
    .refine((v) => v.rows * v.columns <= 50000, 'Table exceeds 50,000 cells.'),
};

export function creationBlocks(op, input) {
  const { at, rows, columns, ...args } = formattedCreate[op].parse(input);
  const kind = op.split('.')[1];
  const block = { kind, ...args };
  if (kind === 'table') block.cells = Array.from({ length: rows }, () => Array(columns).fill(''));
  return { blocks: [block], ...(at && { target: at.target, placement: at.kind }) };
}

const paragraph = z.strictObject({ kind: z.literal('paragraph'), ...format, superscriptCitations: z.boolean().optional(), text: content.optional(), runs: runs.optional() })
  .refine((v) => Boolean(v.text) !== Boolean(v.runs), 'Supply text or runs.');
const heading = z.strictObject({ kind: z.literal('heading'), ...format, level: z.int().min(1).max(9), text: content });
const equation = z.strictObject({ kind: z.literal('equation'), ...format, args: equationArgs.refine(
  (v) => !v.target && !v.placement && !v.inline, 'Use runs for inline math.') });
export const tableBlock = z.strictObject({
  kind: z.literal('table'), ...format, repeatHeader: z.boolean().optional(), threeLine: z.boolean().optional(),
  cells: z.array(z.array(cell).min(1)).min(1).refine((rows) => rows.every((r) => r.length === rows[0].length), 'Unequal row widths.'),
});
export const composeArgs = z.strictObject({
  blocks: z.array(z.discriminatedUnion('kind', [paragraph, heading, equation, tableBlock])).min(1),
  superscriptCitations: z.boolean().optional().describe('Superscript numeric [n] citations in paragraph text.'),
  target: equationArgs.shape.target, placement: equationArgs.shape.placement,
}).refine((v) => !v.placement || v.target, 'Placement requires a target.');
export const cellArgs = z.strictObject({ nodeId: id, rowIndex: z.int().nonnegative(), columnIndex: z.int().nonnegative(), runs });
