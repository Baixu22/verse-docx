import { fail } from './contracts.mjs';
import { child, children, descendants, attr, textOf } from './package-evidence.mjs';
import { element as w, paragraphText, structure } from './docx-structure.mjs';

function staticRow(p) {
  const links = descendants(p, 'hyperlink').filter((l) => attr(l, 'anchor'));
  if (links.length !== 1 || descendants(p, 'instrText').length || descendants(p, 'fldSimple').length) return;
  const parts = descendants(p, 'r').flatMap((r) => children(r).filter((n) => n.name === 'w:tab' || n.name === 'w:t'));
  const tab = parts.findLastIndex((n) => n.name === 'w:tab');
  if (tab < 0) return;
  const digits = parts.slice(tab + 1);
  const text = parts.slice(0, tab).map(textOf).join('').trim();
  const pageNumber = digits.map(textOf).join('').trim();
  if (!text) return;
  return { text, pageNumber, target: attr(links[0], 'anchor'), digits };
}

function rows(body) {
  return children(body, 'p').map(staticRow).filter(Boolean);
}

export function staticEntries(body) {
  return rows(body).map(({ text, pageNumber, target }, i) => ({
    index: i + 1, text, pageNumber, targets: [target],
  }));
}

function tocBlock(node) {
  if (!['w:p', 'w:sdt', 'w:ins', 'w:del', 'mc:AlternateContent'].includes(node.name)) return false;
  if (descendants(node, 'tbl').length || descendants(node, 'sectPr').length || descendants(node, 'drawing').length) return false;
  const code = [...descendants(node, 'instrText').map(textOf),
    ...descendants(node, 'fldSimple').map((f) => attr(f, 'instr'))].join('');
  // A plain PAGEREF in body text is a cross-reference, even directly after the contents.
  const pageEntry = /\bPAGEREF\b/iu.test(code) && descendants(node, 'r').some((r) => child(r, 'tab'));
  return /\bTOC\b/iu.test(code) || pageEntry || !!staticRow(node) ||
    /^(TOC|目录)\s*[1-9]$/iu.test(attr(child(child(node, 'pPr'), 'pStyle'), 'val') ?? '') ||
    (!paragraphText(node) && descendants(node, 'fldChar').length > 0);
}

export function rebuildToc(bytes, { title, maxLevel = 3, tabPosition, beforeHeading, includeBeforeTitle = true }) {
  const { body, level, pack } = structure(bytes);
  const blocks = children(body);
  const titles = blocks.filter((p) => p.name === 'w:p' && paragraphText(p) === title.trim());
  if (titles.length !== 1) fail('AMBIGUOUS_TARGET', 'Select one existing contents title.');
  const start = blocks.indexOf(titles[0]) + 1;
  let end = start;
  while (end < blocks.length && tocBlock(blocks[end])) end++;
  if (beforeHeading && paragraphText(blocks[end]) !== beforeHeading.trim())
    fail('TOC_UNVERIFIED', 'The requested first body heading does not immediately follow the contents.');
  const candidates = [...(includeBeforeTitle ? blocks.slice(0, start - 1) : []), ...blocks.slice(end)];
  const headings = candidates.filter((p) => level(p) <= maxLevel && paragraphText(p));
  if (!headings.length) fail('TOC_UNVERIFIED', 'No outline headings found outside the contents.');
  const section = blocks.slice(start - 1).map((p) => p.name === 'w:sectPr' ? p : child(child(p, 'pPr'), 'sectPr')).find(Boolean);
  const margin = child(section, 'pgMar');
  const width = tabPosition ?? (Number(attr(child(section, 'pgSz'), 'w')) - Number(attr(margin, 'left')) -
    Number(attr(margin, 'right')) - Number(attr(margin, 'gutter') ?? 0));
  if (!Number.isSafeInteger(width) || width < 1) fail('TOC_GEOMETRY', 'Set tabPosition in twips.');
  const bookmarks = descendants(body, 'bookmarkStart');
  const names = new Set(bookmarks.map((b) => attr(b, 'name')?.toLowerCase()));
  let id = Math.max(0, ...bookmarks.map((b) => Number(attr(b, 'id')) || 0));
  const run = (value) => w('r', {}, [value == null ? w('tab') : w('t', {}, [{ type: 'text', text: value }])]);
  const items = headings.map((p) => {
    let anchor = children(p, 'bookmarkStart').map((b) => attr(b, 'name')).find((name) => /^VerseHeading\d+$/u.test(name));
    if (!anchor) {
      do { anchor = 'VerseHeading' + (++id); } while (names.has(anchor.toLowerCase()));
      const props = child(p, 'pPr');
      p.elements.splice(props ? p.elements.indexOf(props) + 1 : 0, 0, w('bookmarkStart', { id, name: anchor }));
      p.elements.push(w('bookmarkEnd', { id }));
    }
    const tabs = w('tabs', {}, [w('tab', { val: 'right', leader: 'dot', pos: width })]);
    const props = w('pPr', {}, [tabs, w('ind', { left: (level(p) - 1) * 360, firstLine: 0 }), w('outlineLvl', { val: 9 })]);
    return w('p', {}, [props, w('hyperlink', { anchor }, [run(paragraphText(p)), run(), run('1')])]);
  });
  body.elements = [...blocks.slice(0, start), ...items, ...blocks.slice(end)];
  return pack();
}

export function reviseStatic(bytes, entries) {
  const { body, pack } = structure(bytes);
  const stored = rows(body);
  if (stored.length !== entries.length) fail('TOC_UNVERIFIED', 'Static contents changed during rendering.');
  const updates = [];
  for (const [index, row] of stored.entries()) {
    const entry = entries[index];
    if (entry.target !== row.target || entry.pageNumber !== row.pageNumber || entry.text !== row.text)
      fail('TOC_UNVERIFIED', 'Static entry differs from the rendered evidence.');
    if (entry.pageMatch) continue;
    const to = String(entry.targetPageNumber);
    row.digits.forEach((n, i) => { n.elements = [{ type: 'text', text: i ? '' : to }]; });
    updates.push({ target: row.target, from: row.pageNumber, to });
  }
  return { updates, bytes: updates.length ? pack() : bytes };
}
