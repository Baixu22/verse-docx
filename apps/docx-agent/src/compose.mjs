import { superscriptCitations } from './citation-text.mjs';
import xml from 'xml-js';
import { mathValue, namespaces } from './equation.mjs';
import { composeArgs, cellArgs, escape, parseProperties } from './compose-contracts.mjs';
import { convertMath } from './math-conversion.mjs';
import { attr, child, children, descendants, textOf } from './package-evidence.mjs';
import { collectBlocks } from './inventory.mjs';

const asInline = (v) => ({ ...v, inline: true });
export function expressions(blocks) {
  return blocks.flatMap((block) => {
    if (block.kind === 'equation') return [block.args];
    const items = block.cells ? block.cells.flat() : [block];
    return items.flatMap((item) => (item.runs ?? []).filter((r) => r.latex).map(asInline));
  });
}

function properties(profile, name, replacements) {
  const base = parseProperties(profile?.[name], name);
  const elements = base?.elements ?? [];
  for (const [key, value] of Object.entries(replacements)) {
    if (!value) continue;
    const item = xml.xml2js(value).elements[0];
    const index = elements.findIndex((e) => e.name === 'w:' + key);
    if (index >= 0) elements[index] = item;
    else if (key.endsWith('Style')) elements.unshift(item);
    else elements.push(item);
  }
  return elements.length ? '<w:' + name + '>' + xml.js2xml({ elements }) + '</w:' + name + '>' : '';
}
const val = (key, value) => value == null ? '' : '<w:' + key + ' w:val="' + escape(String(value)) + '"/>';
function renderRuns(items, math, profile, cite) {
  return (cite ? superscriptCitations(items) : items).map((r) => {
    if (!r.text) return mathValue(asInline(r), math);
    const format = properties(profile, 'rPr', {
      b: val('b', r.bold), i: val('i', r.italic), vertAlign: val('vertAlign', r.script),
    });
    return '<w:r>' + format + '<w:t xml:space="preserve">' + escape(r.text) + '</w:t></w:r>';
  }).join('');
}

function renderTable({ styleId, formatProfile, cells, threeLine, repeatHeader = threeLine }, math) {
  const line = (edge, size) => '<w:' + edge + (size ? ' w:val="single" w:sz="' + size + '" w:color="000000"/>' : ' w:val="nil"/>');
  const borders = threeLine && '<w:tblBorders>' + line('top', 12) + line('left') + line('bottom', 12) +
    line('right') + line('insideH') + line('insideV') + '</w:tblBorders>';
  const table = properties(formatProfile, 'tblPr', { tblStyle: val('tblStyle', styleId), tblBorders: borders });
  const width = Math.floor(9000 / cells[0].length);
  const grid = ('<w:gridCol w:w="' + width + '"/>').repeat(cells[0].length);
  const rows = cells.map((row, index) => {
    const header = repeatHeader && !index ? '<w:trPr><w:tblHeader/></w:trPr>' : '';
    const border = threeLine && !index ? '<w:tcPr><w:tcBorders>' + line('bottom', 6) + '</w:tcBorders></w:tcPr>' : '';
    return '<w:tr>' + header + row.map((cell) => {
      const items = typeof cell === 'string' ? (cell ? [{ text: cell }] : []) : cell.runs;
      return '<w:tc>' + border + '<w:p>' + (formatProfile?.pPr ?? '') +
        renderRuns(items, math, formatProfile) + '</w:p></w:tc>';
    }).join('') + '</w:tr>';
  }).join('');
  return '<w:tbl>' + table + '<w:tblGrid>' + grid + '</w:tblGrid>' + rows + '</w:tbl>';
}

export function renderBlocks({ blocks, superscriptCitations }, math) {
  let cite = superscriptCitations;
  return blocks.map((block) => {
    if (block.kind === 'heading' && /(?:参考文献|references|bibliography)$/iu.test(block.text.trim())) cite = false;
    if (block.kind === 'table') return renderTable(block, math);
    const { kind, level, styleId, formatProfile, args } = block;
    const pPr = properties(formatProfile, 'pPr', {
      pStyle: val('pStyle', styleId ?? args?.styleId ?? (level && !formatProfile?.pPr ? 'Heading' + level : undefined)),
      spacing: args?.spacing && '<w:spacing w:line="' + args.spacing.line + '" w:lineRule="' + args.spacing.lineRule + '"/>',
      ind: args && (!formatProfile?.pPr || args.firstLine != null) && '<w:ind w:firstLine="' + (args.firstLine ?? 0) + '"/>',
      jc: args && val('jc', args.alignment ?? 'center'), outlineLvl: level && val('outlineLvl', level - 1),
    });
    const value = args ? mathValue(args, math) + (args.number ? renderRuns([{ text: '（' + args.number + '）' }], math, formatProfile) : '')
      : renderRuns(block.runs ?? [{ text: block.text }], math, formatProfile, (block.superscriptCitations ?? cite) && kind === 'paragraph');
    return '<w:p>' + pPr + value + '</w:p>';
  }).join('');
}

// Shared native replacement only accepts inline math. A block control keeps rich content
// synchronized. Unwrapping it in SDK 2.26 can reorder existing paragraphs on export.
const cellTag = 'verse-rich-cell';

async function sharedContent(doc, value, expectedRevision, { paragraph, length = 0, cell, existing } = {}) {
  const elements = xml.xml2js('<root>' + value + '</root>', { captureSpacesBetweenElements: true }).elements[0].elements;
  for (const node of elements) {
    node.attributes = { ...node.attributes, 'xmlns:w': namespaces.w, 'xmlns:m': namespaces.m };
  }
  const content = xml.js2xml({ elements });
  const start = paragraph && { kind: 'text', blockId: paragraph.nodeId, offset: 0 };
  let target = existing;
  let revision = expectedRevision;
  if (!target) {
    const created = await doc.create.contentControl({
      kind: 'block', expectedRevision, ...(cell && { tag: cellTag }),
      ...(start && { at: { kind: 'selection', start, end: { ...start, offset: length } } }),
    });
    target = created.contentControl;
    if (!created.success || !target) throw new Error('Could not create the shared content control.');
    revision = String(Number(expectedRevision) + 1);
  }
  try {
    const receipt = await doc.contentControls.replaceContent({ target, content, format: 'ooxml', expectedRevision: revision });
    if (!receipt.success) throw new Error('Shared content replacement failed.');
    return { receipt, contentControl: target, document: { revision: Number(revision) + 1 } };
  } catch (error) {
    if (existing) throw error;
    throw Object.assign(error, { details: { ...error.details, partialControl: target } });
  }
}

// Native block insertion needs a nonempty body paragraph. The receipt fixes its identity and revision.
export async function writeBlocks(doc, value, expectedRevision, target, placement = 'after') {
  const shared = doc.openResult?.collaboration;
  if (shared && !target) return sharedContent(doc, value, expectedRevision);
  const created = await doc.create.paragraph({ text: '…', expectedRevision, ...(target && { at: { kind: placement, target } }) });
  if (!created.success || !created.paragraph) return created;
  try {
    if (shared) return await sharedContent(doc, value, String(created.evaluatedRevision), { paragraph: created.paragraph, length: 1 });
    return await doc.replace({ target: created.paragraph, type: 'ooxml', value, namespaces,
      expectedRevision: String(created.evaluatedRevision) });
  } catch (error) {
    throw Object.assign(error, { details: { ...error.details, partialCompose: created.paragraph } });
  }
}

export async function compose(doc, { expectedRevision, ...input }, converted) {
  const args = composeArgs.parse(input);
  const math = converted ?? await convertMath(expressions(args.blocks));
  const kind = args.blocks.length === 1 && args.blocks[0].kind;
  const previous = kind && kind !== 'equation' && new Set((await collectBlocks(doc)).map((b) => b.nodeId));
  const result = await writeBlocks(doc, renderBlocks(args, math), expectedRevision, args.target, args.placement);
  if (previous && result.receipt?.success) {
    const added = (await collectBlocks(doc)).filter((b) => !previous.has(b.nodeId) &&
      (b.nodeType === kind || (kind === 'paragraph' && ['heading', 'listItem'].includes(b.nodeType))));
    if (added.length !== 1) throw new Error('Cannot identify the inserted ' + kind + '.');
    result[kind] = { kind: 'block', nodeType: added[0].nodeType, nodeId: added[0].nodeId };
  }
  return result;
}

function simpleTable(fragment, rows, columns, shared = false) {
  const root = xml.xml2js(fragment, { captureSpacesBetweenElements: true }).elements[0];
  const cells = children(root, 'tr').map((row) => children(row, 'tc'));
  if (cells.length !== rows || cells.some((r) => r.length !== columns) ||
      descendants(root, 'tbl').length || ['gridSpan', 'vMerge', 'hMerge', 'drawing', 'hyperlink', 'fldSimple',
        'fldChar', ...(!shared ? ['sdt'] : []), 'bookmarkStart', 'commentRangeStart', 'ins', 'del', 'object'].some((key) => descendants(root, key).length))
    throw new Error('Expected a rectangular table without merged cells, embedded objects, fields or review markup.');
  return { root, cells };
}

// The SDK accepts native OOXML only at body paragraphs. Stage a sibling copy, verify it, then retire the original.
export async function setCellContent(doc, { expectedRevision, ...input }, converted) {
  const { nodeId, rowIndex, columnIndex, runs } = cellArgs.parse(input);
  const table = { kind: 'block', nodeType: 'table', nodeId };
  const { cells } = await doc.tables.getCells({ nodeId });
  const rows = 1 + Math.max(...cells.map((c) => c.rowIndex));
  const columns = 1 + Math.max(...cells.map((c) => c.columnIndex));
  const address = cells.find((c) => c.rowIndex === rowIndex && c.columnIndex === columnIndex);
  if (!address)
    throw new Error('Missing target cell.');
  const capture = (tableId) => doc.selection.extractOoxml({ at: {
    kind: 'tableCells', tableId, start: { rowIndex: 0, columnIndex: 0 }, end: { rowIndex: rows - 1, columnIndex: columns - 1 },
  } });
  const original = await capture(nodeId);
  if (String(original.evaluatedRevision) !== expectedRevision) throw new Error('Table revision changed.');
  const shared = Boolean(doc.openResult?.collaboration);
  const source = simpleTable(original.fragment.xml, rows, columns, shared);
  const cell = source.cells[rowIndex][columnIndex];
  const control = child(cell, 'sdt');
  const properties = child(control, 'sdtPr');
  const controlId = attr(child(properties, 'id'), 'val');
  // Reuse only a control that we created and that still occupies the whole cell.
  if (descendants(cell, 'sdt').length && (!controlId || attr(child(properties, 'tag'), 'val') !== cellTag ||
      children(cell).filter((el) => el.name !== 'w:tcPr').length !== 1 || descendants(cell, 'sdt').length !== 1))
    throw new Error('Cannot replace a cell containing unrelated content controls.');
  const existing = control && { kind: 'block', nodeType: 'sdt', nodeId: controlId };
  const paragraphs = children(control ? child(control, 'sdtContent') : cell, 'p');
  const paragraph = paragraphs[0];
  const body = renderRuns(runs, converted ?? await convertMath(expressions([input])));
  cell.elements = [...children(cell, 'tcPr'), { type: 'element', name: 'w:p',
    elements: [...children(paragraph, 'pPr'), ...xml.xml2js('<w:p>' + body + '</w:p>', { captureSpacesBetweenElements: true }).elements[0].elements] }];
  if (shared) {
    if ((!existing && !address.firstParagraphNodeId) || paragraphs.length !== 1) throw new Error('Expected a single paragraph in the target cell.');
    // The SDK derives a table ID from its first paragraph. Wrapping that paragraph changes the ID.
    const tables = async () => (await collectBlocks(doc)).filter((b) => b.nodeType === 'table');
    const index = (await tables()).findIndex((b) => b.nodeId === nodeId);
    if (index < 0) throw new Error('Cannot locate the table in the document body.');
    const content = xml.js2xml({ elements: children(cell, 'p') });
    const result = await sharedContent(doc, content, expectedRevision, {
      cell: true, existing, paragraph: { nodeId: address.firstParagraphNodeId }, length: textOf(paragraph).length,
    });
    try {
      const changed = (await tables())[index];
      const saved = await capture(changed.nodeId);
      const updated = simpleTable(saved.fragment.xml, rows, columns, true).cells[rowIndex][columnIndex];
      const id = attr(child(child(child(updated, 'sdt'), 'sdtPr'), 'id'), 'val');
      if (String(saved.evaluatedRevision) !== String(result.document.revision) || id !== result.contentControl.nodeId)
        throw new Error('Cannot verify the new content control in the target cell.');
      return { ...result, table: { ...table, nodeId: changed.nodeId } };
    } catch (error) {
      throw Object.assign(error, { details: { ...error.details, partialControl: result.contentControl } });
    }
  }
  const value = xml.js2xml({ elements: [source.root] }).replace(/ w14:(?:paraId|textId)="[^"]+"/gu, '');
  const copy = await writeBlocks(doc, value, expectedRevision, table, 'before');
  if (!copy.receipt?.success) throw new Error('No successful staged table receipt.');
  const revision = String(copy.document.revision);
  const blocks = await collectBlocks(doc);
  const previous = blocks[blocks.findIndex((b) => b.nodeId === nodeId) - 1];
  if (previous?.nodeType !== 'table') throw new Error('Cannot locate the staged table.');
  const next = { ...table, nodeId: previous.nodeId };
  try {
    const saved = await capture(next.nodeId);
    const candidate = simpleTable(saved.fragment.xml, rows, columns);
    const signature = (tc) => [textOf(tc), descendants(tc, 'oMath').length,
      descendants(tc, 'vertAlign').map((node) => attr(node, 'val'))];
    if (String(saved.evaluatedRevision) !== revision || JSON.stringify(candidate.cells.flat().map(signature)) !==
        JSON.stringify(source.cells.flat().map(signature))) throw new Error('Staged table differs from the requested content.');
    const result = await doc.blocks.delete({ target: table, expectedRevision: revision });
    if (!result.success) throw new Error('Could not retire original table.');
    return { ...result, table: next };
  } catch (error) {
    throw Object.assign(error, { details: { ...error.details, partialTable: { original: table, staged: next } } });
  }
}
