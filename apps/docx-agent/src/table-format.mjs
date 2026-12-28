import xml from 'xml-js';
import { z } from 'zod';
import { fail } from './contracts.mjs';
import { collectBlocks } from './inventory.mjs';
import { sequence } from './mutations.mjs';
import { attr, child, children, descendants, textOf } from './package-evidence.mjs';
import { acceptanceResult } from './acceptance-evidence.mjs';

const index = z.int().nonnegative();
export const ordinalTarget = z.strictObject({
  tableOrdinal: index, row: index.optional(), column: index.optional(),
}).refine(({ row, column }) => (row == null) === (column == null), 'Specify both row and column.');
const address = (nodeType, nodeId) => ({ kind: 'block', nodeType, nodeId });

// The SDK flattens only top-level tables in blocks.list. Match paragraph identities,
// never zip the two lists by ordinal (a nested table would shift all subsequent IDs).
export async function tableAddresses(doc, blocks) {
  const result = new Map();
  const paragraphs = new Map(blocks.filter((b) => b.tableContext).map((b) => [b.nodeId, b.tableContext]));
  if (!paragraphs.size || !doc.tables?.getCells) return result;
  for (const { nodeType, nodeId } of await collectBlocks(doc)) {
    if (nodeType !== 'table') continue;
    const { cells } = await doc.tables.getCells({ nodeId });
    const ordinals = new Set(cells.map((c) => paragraphs.get(c.firstParagraphNodeId))
      .filter((ctx) => ctx && ctx.parentTableOrdinal == null).map((ctx) => ctx.tableOrdinal));
    if (ordinals.size !== 1) continue;
    const [ordinal] = ordinals;
    if (result.has(ordinal)) fail('AMBIGUOUS_TARGET', 'Duplicate SDK table address.');
    result.set(ordinal, { nodeId, cells });
  }
  return result;
}

export async function resolveTableTargets(doc, prepared) {
  let map;
  for (const entry of prepared) {
    const { args } = entry.step;
    if (args.target?.tableOrdinal === undefined) continue;
    if (args.nodeId !== undefined || args.in !== undefined || entry.step.bind?.nodeId)
      fail('CONFLICTING_TARGET', 'Use one body table selector.');
    const { tableOrdinal, row, column } = ordinalTarget.parse(args.target);
    map ??= await tableAddresses(doc, (await doc.extract()).blocks);
    const table = map.get(tableOrdinal);
    const cell = table?.cells.find((c) => c.rowIndex === row && c.columnIndex === column);
    const target = row == null ? address('table', table?.nodeId) : address('tableCell', cell?.nodeId);
    if (!target.nodeId) fail('TARGET_MISSING', 'No writable table or cell at these coordinates.');
    const resolved = { ...args, target };
    if (entry.op.schema) entry.op.schema.parse(resolved);
    entry.step = { ...entry.step, args: resolved };
  }
}

const size = z.number().min(0.25).max(12).multipleOf(0.125);
export const threeLineArgs = z.strictObject({
  target: z.union([z.strictObject({ tableOrdinal: index }), z.strictObject({
    kind: z.literal('block'), nodeType: z.literal('table'), nodeId: z.string().min(1),
  })]),
  outerPt: size.optional(), headerPt: size.optional(), repeatHeader: z.boolean().optional(),
  fontSizePt: z.number().positive().max(1638).multipleOf(0.5).optional(),
});

export async function applyThreeLine(doc, { expectedRevision, target, outerPt = 1.5, headerPt = 0.75,
  repeatHeader = true, fontSizePt }) {
  const { nodeId } = target;
  const { cells } = await doc.tables.getCells({ nodeId });
  const { node } = await doc.getNodeById({ id: nodeId });
  const rows = node.table?.rows;
  if (!rows?.length || !cells.length || cells.some((cell) => !cell.nodeId || (!cell.rowIndex && cell.rowspan > 1)))
    fail('UNSUPPORTED_TABLE', 'A complete header row with addressable cells is required.');
  const last = cells.at(-1);
  const fragment = await doc.selection.extractOoxml({ at: {
    kind: 'tableCells', tableId: nodeId, start: { rowIndex: 0, columnIndex: 0 },
    end: { rowIndex: last.rowIndex, columnIndex: last.columnIndex },
  } });
  if (String(fragment.evaluatedRevision) !== expectedRevision) fail('STALE_REVISION', 'The table changed.');
  const table = child(xml.xml2js(fragment.fragment.xml), 'tbl');
  const tcByParagraph = new Map(children(table, 'tr').flatMap((r) => children(r, 'tc').map((tc) =>
    [attr(descendants(tc, 'p')[0], 'paraId'), child(tc, 'tcPr')])));
  if (cells.some((c) => !c.firstParagraphNodeId || !tcByParagraph.has(c.firstParagraphNodeId)))
    fail('UNSUPPORTED_TABLE', 'Cannot map all stored cell properties to their SDK addresses.');
  const ranges = [];
  if (fontSizePt) for (const row of rows) for (const cell of row.cells) for (const block of cell.content) {
    const inlines = (block.paragraph ?? block.heading)?.inlines;
    if (!inlines) continue;
    if (!block.paragraphIds?.paraId || inlines.some((s) => !s.run || typeof s.run.text !== 'string'))
      fail('UNSUPPORTED_TABLE', 'Use fontSizePt only on plain text cell paragraphs.');
    const end = inlines.reduce((n, s) => n + s.run.text.length, 0);
    if (end) ranges.push({ blockId: block.paragraphIds.paraId, start: 0, end });
  }
  const seq = sequence(doc, expectedRevision);
  const border = (lineWeightPt) => ({ lineStyle: lineWeightPt ? 'single' : 'none', lineWeightPt: lineWeightPt || 0.5, color: '000000' });
  for (const applyTo of ['all', 'top', 'bottom'])
    await seq.invoke('tables.setBorders', { target, mode: 'applyTo', applyTo, border: border(applyTo === 'all' ? 0 : outerPt) }, true);
  await seq.invoke('tables.clearShading', { target }, true);
  for (const cell of cells) {
    const target = address('tableCell', cell.nodeId);
    const props = tcByParagraph.get(cell.firstParagraphNodeId);
    if (child(props, 'shd')) await seq.invoke('tables.clearShading', { target }, true);
    for (const override of children(child(props, 'tcBorders'))) {
      const name = override.name.split(':').at(-1);
      const edge = ({ tl2br: 'diagonalDown', tr2bl: 'diagonalUp', start: 'left', end: 'right' })[name] ?? name;
      if (edge === 'bottom' && !cell.rowIndex) continue;
      if (!['none', 'nil'].includes(attr(override, 'val')))
        await seq.invoke('tables.clearBorder', { target, edge }, true);
    }
    if (!cell.rowIndex) await seq.invoke('tables.setBorder', { target, edge: 'bottom', ...border(headerPt) }, true);
  }
  await seq.invoke('tables.setRowOptions', { nodeId, rowIndex: 0, repeatHeader }, true);
  for (const range of ranges) await seq.invoke('format.apply', { ...range, inline: { fontSize: fontSizePt } }, true);
  return { ...seq.finish(), table: target };
}

export function xmlTables(pkg) {
  const tables = [];
  function visit(n) {
    for (const el of children(n)) {
      if (el.name === 'w:tbl') tables.push(el);
      visit(el);
    }
  }
  visit(child(pkg?.parts.get('word/document.xml'), 'body'));
  return tables;
}

export function checkTableFormat(rule, pkg) {
  const { tableOrdinal, topPt = 1.5, bottomPt = 1.5, headerPt = 0.75, fontSizePt } = rule.args;
  const table = xmlTables(pkg)[tableOrdinal];
  const checks = [];
  const add = (property, actual, expected, row, column) =>
    checks.push({ property, actual, expected, row, column, ok: actual === expected });
  if (!pkg || pkg.missing.length || !table) return acceptanceResult(rule, !pkg || pkg.missing.length ? 'unknown' : 'failed',
    'Missing table or package evidence.', { tableOrdinal });
  const shading = rule.kind === 'tableShading';
  const props = child(table, 'tblPr');
  const borders = child(props, 'tblBorders');
  const width = (edge) => !edge || ['nil', 'none'].includes(attr(edge, 'val')) ? 0
    : attr(edge, 'val') === 'single' ? Number(attr(edge, 'sz')) / 8 : attr(edge, 'val') ?? 'unknown';
  if (shading) add('tblPr.shd', !!child(props, 'shd'), false);
  else {
    for (const edge of ['top', 'bottom', 'left', 'right', 'start', 'end', 'insideH', 'insideV'])
      add(edge, width(child(borders, edge)), ({ top: topPt, bottom: bottomPt })[edge] ?? 0);
  }
  let runs = 0, cellCount = 0;
  for (const [ri, row] of children(table, 'tr').entries()) {
    for (const [ci, cell] of children(row, 'tc').entries()) {
      cellCount++;
      const tc = child(cell, 'tcPr');
      if (shading) { add('tcPr.shd', !!child(tc, 'shd'), false, ri, ci); continue; }
      const lines = child(tc, 'tcBorders');
      if (!ri) add('header', width(child(lines, 'bottom')), headerPt, ri, ci);
      for (const line of children(lines)) {
        if (ri || line.name !== 'w:bottom') add(line.name, width(line), 0, ri, ci);
      }
      if (fontSizePt) for (const p of children(cell, 'p')) for (const run of descendants(p, 'r')) {
        if (run.name !== 'w:r' || !descendants(run, 't').some((t) => textOf(t).trim())) continue;
        runs++;
        add('fontSizePt', Number(attr(child(child(run, 'rPr'), 'sz'), 'val')) / 2, fontSizePt, ri, ci);
      }
    }
  }
  const status = checks.some((c) => !c.ok) ? 'failed' : !cellCount || (fontSizePt && !runs) ? 'unknown' : 'passed';
  return acceptanceResult(rule, status, 'Checked stored table and cell overrides.', { tableOrdinal, checks, cellCount, runs });
}
