import { attr, child, children, descendants } from './package-evidence.mjs';
import { scanFields } from './field-structure.mjs';

export const compact = (s) => String(s ?? '').replace(/[\s\u00ad]/gu, '');
export function group(items, key) {
  const map = new Map();
  for (const item of items) {
    const k = key(item);
    if (!k) continue;
    if (!map.has(k)) map.set(k, []);
    map.get(k).push(item);
  }
  return map;
}

// Only accept complete line sequences. No substring or occurrence-order guesses
// for duplicate body text. A unique outline may independently locate a heading.
export function lineResolver(evidence) {
  const rows = evidence.lines.map((line) => ({ ...line, key: compact(line.text) })).filter((l) => l.key);
  const index = group(rows.keys(), (i) => rows[i].key[0]);
  return (text, onPage) => {
    const hits = [];
    for (const start of index.get(text[0]) ?? []) {
      if (onPage && rows[start].page !== onPage) continue;
      let pos = 0, i = start;
      while (pos < text.length && i < rows.length && text.startsWith(rows[i].key, pos)) pos += rows[i++].key.length;
      if (pos === text.length) hits.push(rows.slice(start, i));
      if (hits.length > 1) return;
    }
    return hits[0];
  };
}

function storedToc(field, paragraphIndex, location) {
  const entries = [];
  for (const [p, row] of field.rows) {
    if (!row.text.trim()) continue;
    const tab = row.text.lastIndexOf('\t');
    const text = (tab < 0 ? row.text : row.text.slice(0, tab)).trim();
    const pageNumber = tab < 0 ? '' : row.text.slice(tab + 1).trim();
    entries.push({ index: entries.length + 1, text, pageNumber, targets: [...row.targets],
      paragraphIndex: paragraphIndex.get(p.node), page: location.get(p)?.page });
  }
  return { start: field.start, end: field.end, entries, page: entries[0]?.page, instruction: field.code.trim() };
}

// Find a changed inline field result only when the surrounding literal text
// identifies one whole PDF line and one field in the source paragraph.
function printedResult(field, fields, lines, occurrences) {
  const text = compact(field.paragraph?.text), cache = compact(field.result);
  if (!cache || !text || occurrences.get(text)?.length !== 1 || fields.length !== 1) return;
  const parts = text.split(cache);
  if (parts.length !== 2 || !parts.join('')) return;
  const [prefix, suffix] = parts;
  const hits = [];
  for (const line of lines) {
    const value = compact(line.text);
    if (!value.startsWith(prefix) || !value.endsWith(suffix)) continue;
    const result = value.slice(prefix.length, value.length - suffix.length);
    if (!result || (field.fieldType === 'PAGEREF' && !/^(?:\d+|[ivxlcdm]+)$/iu.test(result))) continue;
    hits.push({ ...line, printedResult: result });
    if (hits.length > 1) return;
  }
  return hits[0];
}

export function mapPdfContent({ body, level }, evidence, blocks) {
  const scan = scanFields(body);
  const paragraphIndex = new Map(descendants(body, 'p').map((p, i) => [p, i + 1]));
  const byText = group(scan.paragraphs, (p) => compact(p.text));
  const subjects = blocks.filter((b) => compact(b.text));
  const sdk = group(subjects, (b) => compact(b.text));
  const titles = group(evidence.outline.filter(([, , page]) => page > 0 && page <= evidence.pages.length), (e) => compact(e[1]));
  const resolve = lineResolver(evidence);
  const location = new Map(), sequences = new Map(), mapped = [];
  const fieldsAt = group(scan.fields, (f) => f.paragraph);
  const visible = new Map();
  for (const p of scan.paragraphs) {
    const key = compact(p.text);
    if (!key) continue;
    const outlineLevel = level(p.node);
    const outline = titles.get(key);
    const unique = byText.get(key).length === 1;
    const heading = outlineLevel && outline?.length === 1 &&
      byText.get(key).filter((r) => level(r.node)).length === 1 ? outline[0][2] : undefined;
    const sequence = unique ? resolve(key, heading) : undefined;
    let line = sequence?.[0];
    if (!line && !heading && unique && fieldsAt.get(p)?.length === 1) {
      const [field] = fieldsAt.get(p);
      if (field.target && scan.balanced) {
        line = printedResult(field, fieldsAt.get(p), evidence.lines, byText);
        if (line) visible.set(field, line.printedResult);
      }
    }
    const page = heading ?? line?.page;
    if (!page || !evidence.pages[page - 1]) continue;
    if (sequence) sequences.set(p, sequence);
    const row = { paragraphIndex: paragraphIndex.get(p.node), text: p.text.trim(), page, endPage: sequence?.at(-1)?.page ?? page,
      leftPt: line?.leftPt, topPt: line?.topPt, outlineLevel,
      evidence: sequence ? 'pdf-line-sequence' : heading ? 'pdf-outline' : 'pdf-field-context' };
    location.set(p, row);
    const candidates = sdk.get(key);
    const id = attr(p.node, 'paraId');
    const block = (id && candidates?.find((b) => b.nodeId === id)) ?? (unique && candidates?.length === 1 ? candidates[0] : undefined);
    if (block) mapped.push({ ...row, text: block.text, nodeId: block.nodeId, type: block.type });
  }
  const fields = scan.fields.map((field, i) => {
    const { code, fieldType, result, target, paragraph } = field;
    const line = location.get(paragraph);
    return { index: i + 1, code: code.trim(), fieldType, result: result.trim(), target, story: 'main',
      complete: !!field.end && scan.balanced, paragraphIndex: paragraphIndex.get(paragraph?.node),
      page: line?.page === line?.endPage ? line?.page : undefined,
      printedResult: visible.get(field) ?? (sequences.has(paragraph) ? result.trim() : undefined) };
  });
  const toc = scan.fields.filter((f) => f.fieldType === 'TOC').map((f, i) => ({
    ...storedToc(f, paragraphIndex, location), index: i + 1, complete: !!f.end && scan.balanced,
  }));
  const bookmarks = scan.bookmarks.filter((b) => b.name).map(({ name, start, offset, paragraph }) => {
    const row = location.get(paragraph);
    let page = row?.page;
    if (row && row.page !== row.endPage) {
      let remaining = compact(paragraph.text.slice(0, offset)).length;
      page = sequences.get(paragraph)?.find((l) => {
        if (remaining < l.key.length) return true;
        remaining -= l.key.length;
        return false;
      })?.page;
    }
    return { name, start, paragraphIndex: paragraphIndex.get(paragraph?.node), story: '1', page };
  });
  return { paragraphs: [...location.values()], bookmarks, fields, toc,
    blocks: { total: mapped.length, unmappedWordParagraphs: subjects.length - mapped.length, items: mapped },
    diagnostics: { fieldsBalanced: scan.balanced, mapping: 'unique PDF lines, outline headings or literal context around a field' } };
}

export function numberBookmarks(manifest, body, printed) {
  const sections = children(body).map((n) => n.name === 'w:sectPr' ? n : child(child(n, 'pPr'), 'sectPr')).filter(Boolean);
  const restarts = sections.flatMap((s, i) => {
    const start = attr(child(s, 'pgNumType'), 'start');
    return start == null ? [] : [{ number: Number(start), page: i ? manifest.sections[i]?.startPage : 1 }];
  });
  for (const bookmark of manifest.bookmarks) {
    const { page } = bookmark;
    if (!page) continue;
    const numbers = printed.get(page) ?? [];
    if (numbers.length === 1) bookmark.adjustedPage = numbers[0].number;
    else if (!numbers.length && restarts.every((r) => r.page)) {
      const restart = restarts.findLast((r) => r.page <= page);
      bookmark.adjustedPage = restart ? restart.number + page - restart.page : page;
    }
  }
}
