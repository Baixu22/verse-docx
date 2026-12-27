import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { fail } from './contracts.mjs';
import { collect, collectBlocks, paragraphNodes } from './inventory.mjs';

// Use stable SDK identities and facts, not per-session refs, receipts or snippets.
export async function listRows(doc, story) {
  const { items } = await collect((w) => doc.lists.list({ ...w, ...(story && { in: story }) }));
  return items.map(({ id, address, nodeId, listId, marker, ordinal, path, level, kind, text }) => ({
    id, nodeId: address?.nodeId ?? nodeId,
    address: address ?? { kind: 'block', nodeType: 'listItem', nodeId },
    listId, marker, ordinal, path, level, kind, text: text ?? '',
  }));
}

export async function sectionRows(doc) {
  const { items } = await collect((w) => doc.sections.list(w));
  return items.map(({ handle, ...row }) => row);
}

export function paragraphFlow(model) {
  const flow = new Map();
  const keys = ['pageBreakBefore', 'keepWithNext', 'keepLines', 'keepLinesTogether', 'widowControl'];
  const project = (props) => Object.fromEntries(keys.filter((key) => props?.[key] !== undefined).map((key) => [key, props[key]]));
  for (const [id, node] of paragraphNodes(model)) {
    const paragraph = node.paragraph ?? node.heading;
    const direct = project(paragraph.props), effective = project(paragraph.resolved);
    if (Object.keys(direct).length || Object.keys(effective).length) flow.set(id, { direct, effective });
  }
  return flow;
}

function digest(value) {
  // Clients may serialize named arguments in a different order. Array and step order matters.
  const stable = JSON.stringify(value, (_, item) => item && typeof item === 'object' && !Array.isArray(item)
    ? Object.fromEntries(Object.keys(item).sort().map((key) => [key, item[key]])) : item);
  return createHash('sha256').update(stable).digest('hex');
}

function exceeded(domain, id, property) {
  fail('IMPACT_EXCEEDED', 'Unexpected changes outside the reviewed scope. Inspect before continuing.', { domain, id, property });
}

function indexRows(domain, rows, idOf) {
  const table = new Map();
  for (const row of rows) {
    const id = idOf(row);
    if (!id || table.has(id)) fail('INCOMPLETE_IMPACT', 'Missing or ambiguous ' + domain + ' identity.');
    table.set(id, row);
  }
  return table;
}

function compareRows(domain, before, after, idOf, validate) {
  const old = indexRows(domain, before, idOf), current = indexRows(domain, after, idOf);
  if (validate && !isDeepStrictEqual([...old.keys()], [...current.keys()])) exceeded(domain, undefined, 'membership/order');
  const changed = [];
  for (const id of new Set([...old.keys(), ...current.keys()])) {
    const a = old.get(id), b = current.get(id);
    if (isDeepStrictEqual(a, b)) continue;
    validate?.(id, a, b);
    changed.push(id);
  }
  return { changed: changed.length, examples: changed.slice(0, 8) };
}

const sequenceOps = new Set(['lists.setType', 'lists.setLevel', 'lists.setValue']);
const sectionOps = { 'sections.setPageMargins': 'margins', 'sections.setColumns': 'columns' };
const nodeId = (row) => row.nodeId;
export const sectionId = (row) => row.address?.sectionId ?? row.id;

async function listScope(doc, steps) {
  const before = await listRows(doc);
  const table = indexRows('lists', before, nodeId);
  const selected = new Set(), sequences = new Set(), levels = new Map(), conversions = new Map();
  const splits = new Set();
  // Other native list operations (creation, definition edits, splitting, etc.) may change
  // membership or share numbering definitions across sequences. Do not promise item scope.
  const broad = steps.some(({ op, args, bind }) => !sequenceOps.has(op) || args.in || Object.keys(bind ?? {}).length);
  if (!broad) {
    for (const { op, args } of steps) {
      const id = args.target?.nodeId;
      const row = table.get(id);
      if (!row?.listId) fail('INCOMPLETE_IMPACT', 'Resolve the list item and its sequence before editing.');
      selected.add(id);
      sequences.add(row.listId);
      if (op === 'lists.setLevel') levels.set(id, args.level);
      if (op === 'lists.setType') conversions.set(row.listId, args.kind);
      if (op === 'lists.setValue') splits.add(id);
    }
  }
  // Connected sets are kept separate: two independent pairs cannot exchange members.
  const merges = new Map();
  if (conversions.size) {
    // Adjacent list rows in lists.list may in fact be separated by a heading or a table.
    const blocks = await collectBlocks(doc);
    const positions = new Map(blocks.map(({ nodeId }, i) => [nodeId, i]));
    for (const row of before) {
      if (!conversions.has(row.listId)) continue;
      const i = positions.get(row.nodeId);
      if (i === undefined) fail('INCOMPLETE_IMPACT', 'Cannot establish list adjacency.');
      for (const neighbor of [blocks[i - 1], blocks[i + 1]]) {
        const other = table.get(neighbor?.nodeId);
        if (other && other.listId !== row.listId &&
            (conversions.get(other.listId) ?? other.kind) === conversions.get(row.listId)) {
          const group = new Set([...(merges.get(other.listId) ?? [other.listId]), ...(merges.get(row.listId) ?? [row.listId])]);
          for (const member of group) merges.set(member, group);
        }
      }
    }
  }
  const affected = before.filter((row) => broad || sequences.has(row.listId) || merges.has(row.listId));
  const summary = {
    scope: broad ? 'document' : 'sequences', selected: selected.size, affected: affected.length,
    protected: before.length - affected.length, listIds: [...sequences],
    possibleMerges: [...merges.keys()].filter((id) => !sequences.has(id)),
    mergeGroups: [...new Set(merges.values())].map((group) => [...group]), possibleSplits: [...splits],
  };
  function protect(id, row, current, splitStart) {
    const allowed = new Set(['marker', 'ordinal', 'path']);
    if (!sequences.has(row.listId) && !merges.has(row.listId)) exceeded('lists', id, 'protected');
    if (levels.has(id) && current.level === levels.get(id)) allowed.add('level');
    if (conversions.has(row.listId) && current.kind === conversions.get(row.listId)) allowed.add('kind');
    if (merges.get(row.listId)?.has(current.listId) || splitStart === row.listId) allowed.add('listId');
    for (const key of Object.keys(row)) {
      if (!allowed.has(key) && !isDeepStrictEqual(row[key], current[key])) exceeded('lists', id, key);
    }
  }
  return {
    summary, before,
    verify: async (handle) => {
      const after = await listRows(handle);
      const splitOrigins = new Map();
      if (splits.size) {
        const original = new Set(before.map((row) => row.listId));
        for (const row of after) {
          if (!row.listId || original.has(row.listId)) continue;
          original.add(row.listId);
          if (splits.has(row.nodeId)) splitOrigins.set(row.listId, table.get(row.nodeId).listId);
        }
      }
      return compareRows('lists', before, after, nodeId, broad ? undefined :
        (id, a, b) => protect(id, a, b, splitOrigins.get(b.listId)));
    },
  };
}

async function sectionScope(doc, steps) {
  const before = await sectionRows(doc);
  const table = indexRows('sections', before, sectionId);
  const broad = steps.some(({ op, bind }) => !Object.hasOwn(sectionOps, op) || Object.keys(bind ?? {}).length);
  const allowed = new Map();
  if (!broad) {
    for (const { op, args } of steps) {
      const id = args.target?.sectionId;
      if (!table.has(id)) fail('INCOMPLETE_IMPACT', 'Resolve the section before editing.');
      const paths = allowed.get(id) ?? new Set();
      for (const key of Object.keys(args)) if (key !== 'target') paths.add(sectionOps[op] + '.' + key);
      allowed.set(id, paths);
    }
  }
  const ranges = before.filter((row) => broad || allowed.has(sectionId(row)))
    .map((row) => ({ sectionId: sectionId(row), range: row.range }));
  function protect(id, row, current) {
    const paths = allowed.get(id);
    if (!paths) exceeded('sections', id, 'protected');
    for (const key of new Set([...Object.keys(row), ...Object.keys(current)])) {
      if (isDeepStrictEqual(row[key], current[key])) continue;
      if (key !== 'margins' && key !== 'columns') exceeded('sections', id, key);
      for (const name of new Set([...Object.keys(row[key] ?? {}), ...Object.keys(current[key] ?? {})])) {
        const path = key + '.' + name;
        if (!paths.has(path) && !isDeepStrictEqual(row[key]?.[name], current[key]?.[name])) exceeded('sections', id, path);
      }
    }
  }
  return {
    summary: { scope: broad ? 'document' : 'sections', affected: ranges.length, protected: before.length - ranges.length, ranges },
    before,
    verify: async (handle) => compareRows('sections', before, await sectionRows(handle), sectionId, broad ? undefined : protect),
  };
}

async function styleScope(doc, steps) {
  const model = await doc.get({ options: { includeResolved: true, includeProvenance: false } });
  const ids = new Set();
  let defaults = false;
  for (const { args, bind } of steps) {
    const id = args.target?.styleId ?? args.id;
    if (bind || !id) defaults = true;
    else ids.add(id);
  }
  const styles = model.styles?.paragraph ?? {};
  const targets = new Set(ids);
  // Include descendants, not just paragraphs with an exact styleRef. Character links
  // and other stories may be absent from the projection, so this is a lower bound.
  let count;
  do {
    count = ids.size;
    for (const [id, style] of Object.entries(styles)) if (ids.has(style.basedOn)) ids.add(id);
  } while (ids.size > count);
  function references(value) {
    return [...paragraphNodes(value)].flatMap(([id, node]) => {
      const p = node.paragraph ?? node.heading;
      return defaults || ids.has(p.styleRef) ? [{ id, style: p.styleRef, props: p.resolved, run: p.resolvedRun }] : [];
    });
  }
  const before = references(model);
  return {
    summary: { scope: 'document', references: before.length, styleIds: [...ids], coverage: 'body paragraph references only' },
    before: { references: before, styles: model.styles, defaults: model.docDefaults },
    verify: async (handle) => {
      const current = await handle.get({ options: { includeResolved: true, includeProvenance: false } });
      // A named run patch may update the linked character style and resolved values of
      // descendants, but not the stored properties of other paragraph styles.
      if (steps.every(({ op, bind }) => op === 'styles.apply' && !bind)) {
        const updated = current.styles?.paragraph ?? {};
        for (const id of new Set([...Object.keys(styles), ...Object.keys(updated)])) {
          for (const key of ['basedOn', 'props', 'runProps']) {
            if (key === 'runProps' && targets.has(id)) continue;
            if (!isDeepStrictEqual(styles[id]?.[key], updated[id]?.[key])) exceeded('styles', id, key);
          }
        }
        if (!defaults && !isDeepStrictEqual(model.docDefaults, current.docDefaults)) exceeded('styles', undefined, 'defaults');
      }
      return { ...compareRows('styles', before, references(current), (row) => row.id),
        definitionsChanged: !isDeepStrictEqual([model.styles, model.docDefaults], [current.styles, current.docDefaults]) };
    },
  };
}

async function inspect(doc, steps) {
  const domains = {};
  const lists = steps.filter(({ op }) => op.startsWith('lists.'));
  const sections = steps.filter(({ op }) => op.startsWith('sections.'));
  const styles = steps.filter(({ op }) => op === 'styles.apply' || op === 'styles.create');
  if (lists.length) domains.lists = await listScope(doc, lists);
  if (sections.length) domains.sections = await sectionScope(doc, sections);
  if (styles.length) domains.styles = await styleScope(doc, styles);
  const entries = Object.entries(domains);
  if (!entries.length) return;
  const summary = Object.fromEntries(entries.map(([name, domain]) => [name, domain.summary]));
  summary.confirmation = digest({ steps, summary, before: entries.map(([, domain]) => domain.before) });
  return { summary, async verify(handle) {
    const evidence = {};
    for (const [name, domain] of entries) evidence[name] = { ...domain.summary, ...await domain.verify(handle) };
    return evidence;
  } };
}

export async function editImpact(doc, { steps }) {
  return (await inspect(doc, steps))?.summary ?? { shared: false };
}

export async function confirmImpact(doc, steps, confirmation) {
  const review = await inspect(doc, steps);
  if (confirmation !== review?.summary.confirmation)
    fail(confirmation ? 'IMPACT_CHANGED' : 'IMPACT_CONFIRMATION_REQUIRED',
      'Review verse.editImpact for these steps, then pass the reviewed confirmation as confirmImpact.',
      { impact: review?.summary, applied: [] });
  return review?.verify;
}
