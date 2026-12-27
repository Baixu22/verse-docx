import { fail } from './contracts.mjs';

export async function* pages(fetchPage) {
  let offset = 0;
  let total;
  do {
    const result = await fetchPage({ offset, limit: 100 });
    total ??= result.total;
    if (
      !Number.isSafeInteger(total) || total < 0 || !Array.isArray(result.items) || result.items.length > 100 ||
      result.total !== total ||
      result.page?.offset !== offset ||
      result.page.returned !== result.items.length ||
      offset + result.items.length > total ||
      (!result.items.length && offset < total)
    )
      fail('INCOMPLETE_PAGE', 'Re-read the document at a stable revision.');
    yield result;
    offset += result.items.length;
  } while (offset < total);
}

export async function collect(fetchPage) {
  const items = [];
  for await (const result of pages(fetchPage)) items.push(...result.items);
  return { items };
}

export async function collectBlocks(doc) {
  const blocks = [];
  let offset = 0;
  let total;
  do {
    const result = await doc.blocks.list({ offset, limit: 100, includeText: true });
    total ??= result.total;
    if (!Number.isSafeInteger(total) || total < 0 || result.total !== total || !Array.isArray(result.blocks) ||
        result.blocks.length > 100 || offset + result.blocks.length > total || (!result.blocks.length && offset < total))
      fail('INCOMPLETE_PAGE', 'Re-read the document at a stable revision.');
    blocks.push(...(result.blocks ?? []));
    offset += result.blocks?.length ?? 0;
  } while (offset < total);
  return blocks;
}

export function paragraphNodes(model) {
  const nodes = new Map();
  function visit(part) {
    if (!part || typeof part !== 'object') return;
    const para = part.paragraphIds?.paraId;
    if (para && (part.paragraph || part.heading)) nodes.set(para, part);
    for (const [key, value] of Object.entries(part)) if (key !== 'inlines') visit(value);
  }
  visit(model.body);
  return nodes;
}
