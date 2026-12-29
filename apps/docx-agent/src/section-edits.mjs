import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { remapFragmentIds } from './fragment-ids.mjs';
import { importFragmentParts } from './fragment-parts.mjs';
import { collectBlocks } from './inventory.mjs';
import { sequence } from './mutations.mjs';
import { fail } from './contracts.mjs';
import { attr, child, children, descendants } from './package-evidence.mjs';
import { element, paragraphText, structure } from './docx-structure.mjs';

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

function insertionIndex(body, target, placement) {
  const table = target.nodeType === 'table';
  const matches = children(body, table ? 'tbl' : 'p').filter((node) => {
    const id = attr(table ? descendants(node, 'p')[0] : node, 'paraId');
    return id && target.nodeId === (table ? 'tbl:' : '') + id;
  });
  if (matches.length !== 1) fail('AMBIGUOUS_TARGET', 'Select a unique top-level paragraph or table from this revision.');
  return body.elements.indexOf(matches[0]) + Number(placement !== 'before');
}

export function mergeSection(source, destination, input) {
  const pkg = selectSection(source, input);
  const dest = structure(destination);
  const index = insertionIndex(dest.body, input.target, input.placement);
  const nodes = pkg.blocks.slice(pkg.start, pkg.end);
  for (const node of nodes) {
    if (!['w:p', 'w:tbl', 'w:sdt', 'w:customXml', 'w:ins', 'w:del', 'w:bookmarkStart', 'w:bookmarkEnd'].includes(node.name))
      fail('UNSUPPORTED_FRAGMENT', 'Unexpected section block: ' + node.name);
    for (const props of descendants(node, 'pPr')) {
      if (child(props, 'sectPr')) props.elements = children(props).filter((n) => n.name !== 'w:sectPr');
    }
  }
  const fragment = { elements: nodes };
  for (const kind of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
    for (const n of descendants(fragment, kind)) {
      const id = attr(n, 'id');
      const count = (root, key) => descendants(root, key).filter((el) => attr(el, 'id') === id).length;
      if (!id || count(fragment, 'commentReference') !== 1 || count(fragment, 'commentRangeStart') !== count(fragment, 'commentRangeEnd') ||
          count(pkg.body, 'commentRangeStart') !== count(fragment, 'commentRangeStart'))
        fail('INCOMPLETE_FRAGMENT', 'A comment crosses the section boundary.');
    }
  }
  remapFragmentIds(nodes, dest);
  importFragmentParts(pkg, dest, nodes);
  dest.body.elements.splice(index, 0, ...nodes);
  return dest.pack();
}

export async function copySection(doc, { expectedRevision, source, ...input }, snapshot, applySnapshot) {
  const bytes = Buffer.from(source.data, 'base64');
  if (digest(bytes) !== source.sha256) fail('STALE_SOURCE', 'Source fragment hash mismatch.');
  const targets = (await collectBlocks(doc)).filter((b) => b.nodeId === input.target.nodeId && b.nodeType === input.target.nodeType);
  if (targets.length !== 1) fail('AMBIGUOUS_TARGET', 'Select a single block in this revision.');
  const destination = await snapshot(expectedRevision);
  const data = mergeSection(bytes, destination, input);
  if (String((await doc.info()).revision) !== expectedRevision) fail('STALE_REVISION', 'The document changed during the merge.');
  // Owners that coordinate multiple writers can serialize the compare and replacement.
  const receipt = applySnapshot ? await applySnapshot({ doc, version: expectedRevision, data }) : await doc.replaceFile(data);
  if (!receipt?.replaced || receipt.document?.revision == null) fail('REPLACEMENT_FAILED', 'Missing document replacement receipt.');
  return { success: true, appliedChangeMode: 'direct', document: receipt.document };
}
