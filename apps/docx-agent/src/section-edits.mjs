import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import xml from 'xml-js';
import { z } from 'zod';
import { collectBlocks } from './inventory.mjs';
import { sequence } from './mutations.mjs';
import { fail } from './contracts.mjs';
import { writeBlocks } from './compose.mjs';
import { attr, child, children } from './package-evidence.mjs';
import { element, paragraphText, structure } from './docx-structure.mjs';

const heading = z.string().trim().min(1);
const selector = { heading, level: z.int().min(1).max(9).optional() };
export const deleteArgs = z.strictObject(selector);
export const splitArgs = z.strictObject({
  ...selector, part: z.enum(['section', 'remainder']).default('section'),
  start: z.int().nonnegative().optional().describe('Restart page numbering in the first exported section.'),
});
export const copyArgs = z.strictObject({
  ...selector, source: z.strictObject({ data: z.string().min(1), sha256: z.string().regex(/^[a-f0-9]{64}$/) }),
  target: z.strictObject({ kind: z.literal('block'), nodeType: z.enum(['heading', 'paragraph', 'table']), nodeId: heading }),
  placement: z.enum(['before', 'after']).optional(),
});

function range(items, input, level, text) {
  const matches = items.flatMap((item, i) => level(item) >= 1 && level(item) <= 9 &&
    (!input.level || level(item) === input.level) && text(item)?.trim() === input.heading.trim() ? [i] : []);
  if (matches.length !== 1) fail('AMBIGUOUS_TARGET', 'Select one exact body heading.', { matches: matches.length });
  const start = matches[0];
  let end = start + 1;
  while (end < items.length && !(level(items[end]) <= level(items[start]))) end++;
  return { start, end };
}

export async function deleteSection(doc, { expectedRevision, ...input }) {
  const blocks = await collectBlocks(doc);
  const { start, end } = range(blocks, input, (b) => b.headingLevel, (b) => b.text);
  const targets = blocks.slice(start, end).map(({ nodeType, nodeId }) => ({ kind: 'block', nodeType, nodeId }));
  if (targets.length === blocks.length || targets.some((t) => !t.nodeId) ||
    new Set(blocks.map((b) => b.nodeId)).size !== blocks.length)
    fail('AMBIGUOUS_TARGET', 'Expected distinct block identities and at least one remaining body block.');
  const seq = sequence(doc, expectedRevision);
  for (const target of targets.reverse()) await seq.invoke('blocks.delete', { target });
  const remaining = (await collectBlocks(doc)).map((b) => b.nodeId);
  const expected = [...blocks.slice(0, start), ...blocks.slice(end)].map((b) => b.nodeId);
  if (JSON.stringify(remaining) !== JSON.stringify(expected)) fail('SECTION_CHANGED', 'Unexpected surviving block order.');
  return seq.finish();
}

const digest = (bytes) => createHash('sha256').update(bytes).digest('hex');
const breakOf = (p) => child(child(p, 'pPr'), 'sectPr');
function selectSection(bytes, input) {
  const pkg = structure(bytes);
  const blocks = children(pkg.body).filter((n) => n.name !== 'w:sectPr');
  const { start, end } = range(blocks, input, pkg.level, paragraphText);
  return { ...pkg, blocks, start, end };
}

export async function splitDocument(doc, input, context) {
  if (!context.sourceVersion) fail('RENDER_SOURCE_MISSING', 'Provide a snapshot of the current revision to split a document.');
  const bytes = await readFile(context.sourceFile);
  if (digest(bytes) !== context.sourceVersion) fail('STALE_SOURCE', 'Document changed during split.');
  const { body, pack, blocks, start, end } = selectSection(bytes, input);
  const remainder = input.part === 'remainder';
  // A section's properties follow its content. Group before filtering so that
  // dropping a paragraph that carries a break cannot merge two retained sections.
  const sections = [];
  const inherited = new Map();
  const isStory = (n) => ['w:headerReference', 'w:footerReference'].includes(n.name);
  let kept = [], gap = false;
  for (const [index, block] of blocks.entries()) {
    if (remainder !== (index >= start && index < end)) kept.push(block);
    const section = breakOf(block) ?? (index === blocks.length - 1 && (child(body, 'sectPr') ?? element('sectPr')));
    if (!section) continue;
    for (const ref of children(section).filter(isStory)) inherited.set(ref.name + attr(ref, 'type'), ref);
    if (!kept.length) { gap = true; continue; }
    if (gap) {
      section.elements = [...inherited.values(), ...children(section).filter((n) => !isStory(n))];
    }
    const tail = kept.at(-1);
    if (breakOf(tail)) {
      const props = child(tail, 'pPr');
      props.elements = children(props).filter((n) => n !== section);
    }
    sections.push({ kept, section });
    kept = [];
    gap = false;
  }
  if (kept.length) fail('INCOMPLETE_PACKAGE', 'Missing closing section properties.');
  if (!sections.length) fail('EMPTY_SECTION', 'The requested export would be empty.');
  const firstSection = sections[0].section;
  if (input.start !== undefined) {
    let pg = child(firstSection, 'pgNumType');
    if (!pg) {
      pg = element('pgNumType');
      const nodes = firstSection.elements ??= [];
      const next = nodes.findIndex((n) => ['w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg',
        'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid', 'w:printerSettings', 'w:sectPrChange'].includes(n.name));
      nodes.splice(next < 0 ? nodes.length : next, 0, pg);
    }
    pg.attributes = { ...pg.attributes, 'w:start': String(input.start) };
  }
  const selected = [];
  for (const { kept, section } of sections) {
    selected.push(...kept);
    if (section === sections.at(-1).section) break;
    if (selected.at(-1).name !== 'w:p') selected.push(element('p'));
    const tail = selected.at(-1);
    let props = child(tail, 'pPr');
    if (!props) {
      props = element('pPr');
      (tail.elements ??= []).unshift(props);
    }
    const change = child(props, 'pPrChange');
    const nodes = props.elements ??= [];
    nodes.splice(change ? nodes.indexOf(change) : nodes.length, 0, section);
  }
  body.elements = [...selected, sections.at(-1).section];
  const output = pack();
  return { sourceSha256: digest(bytes), sha256: digest(output), blocks: selected.length, data: Buffer.from(output).toString('base64') };
}

export async function copySection(doc, { expectedRevision, source, target, placement, ...input }) {
  const bytes = Buffer.from(source.data, 'base64');
  if (digest(bytes) !== source.sha256) fail('STALE_SOURCE', 'Source fragment hash mismatch.');
  const { blocks, start, end } = selectSection(bytes, input);
  const nodes = blocks.slice(start, end);
  for (const p of nodes) {
    const props = child(p, 'pPr');
    if (props) props.elements = children(props).filter((n) => n.name !== 'w:sectPr');
  }
  const value = xml.js2xml({ elements: nodes }).replace(/ w14:(?:paraId|textId)="[^"]+"/gu, '');
  if (nodes.some((n) => !['w:p', 'w:tbl'].includes(n.name)) ||
      /\sr:|<w:(?:drawing|pict|object|numPr|comment\w*|footnoteReference|endnoteReference|bookmark\w*|hyperlink|fldChar|fldSimple|sdt|ins|del)\b/u.test(value))
    fail('UNSUPPORTED_FRAGMENT', 'Use splitDocument to retain relationships, numbering, fields or review markup.');
  return writeBlocks(doc, value, expectedRevision, target, placement);
}
