import { acceptanceResult } from './acceptance-evidence.mjs';

function romanPageNumber(value) {
  const text = String(value ?? '').trim().toUpperCase();
  if (!text || !/^M{0,3}(?:CM|CD|D?C{0,3})(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})$/u.test(text)) return;
  const values = { I: 1, V: 5, X: 10, L: 50, C: 100, D: 500, M: 1000 };
  let total = 0;
  for (let index = 0; index < text.length; index++) {
    const current = values[text[index]];
    const next = values[text[index + 1]] ?? 0;
    total += current < next ? -current : current;
  }
  return total;
}

export function pageNumberValue(value) {
  const text = String(value ?? '').trim();
  if (/^[0-9]+$/u.test(text)) {
    const number = Number(text);
    return Number.isSafeInteger(number) && number > 0 ? number : undefined;
  }
  return romanPageNumber(text);
}

function bookmarkIndex(bookmarks) {
  const index = new Map();
  for (const bookmark of bookmarks ?? []) {
    const name = bookmark.name.toLowerCase();
    index.set(name, index.has(name) ? null : bookmark);
  }
  return index;
}

function pageComparison(display, target, { relative = false } = {}) {
  const displayedPageNumber = pageNumberValue(display);
  const targetPage = Number.isSafeInteger(target?.page) && target.page > 0 ? target.page : undefined;
  const targetPageNumber = Number.isSafeInteger(target?.adjustedPage) && target.adjustedPage > 0 ? target.adjustedPage : undefined;
  const pageMatch = relative || displayedPageNumber === undefined || targetPage === undefined || targetPageNumber === undefined
    ? undefined : displayedPageNumber === targetPageNumber;
  return { displayedPageNumber, targetPage, targetPageNumber, pageMatch };
}

export function renderedToc(manifest) {
  const bookmarks = bookmarkIndex(manifest.bookmarks);
  const paragraphs = new Map((manifest.paragraphs ?? []).map((p) => [p.paragraphIndex, p]));
  return (manifest.toc ?? []).map((toc) => ({
    ...toc,
    entries: toc.entries.map((entry) => {
      const targetName = entry.targets?.length === 1 ? entry.targets[0] : undefined;
      const record = targetName && bookmarks.get(targetName.toLowerCase());
      const target = record?.story === '1' && !manifest.toc.some((t) => record.start >= t.start && record.start < t.end) ? record : undefined;
      const paragraph = paragraphs.get(target?.paragraphIndex);
      return {
        ...entry, target: targetName, targetParagraph: paragraph && { index: paragraph.paragraphIndex, text: paragraph.text, outlineLevel: paragraph.outlineLevel },
        ...pageComparison(entry.pageNumber, paragraph ? target : undefined),
      };
    }),
  }));
}

function referencePage(field, target) {
  // The position switch may emit relative text instead of a page number.
  return field.fieldType === 'PAGEREF' ? pageComparison(field.cached, target, { relative: /(?:^|\s)\\p(?:\s|$)/iu.test(field.instruction) }) : {};
}

const clean = (text) => String(text ?? '').replace(/\s+/gu, ' ').trim();

export function checkToc(rule, manifest) {
  const { required = true, minEntries = 0, verifyPageTargets, entries: expected = [] } = rule.args;
  const tables = renderedToc(manifest);
  const entries = tables.flatMap((table) => table.entries.map((row) => {
    const heading = row.targetParagraph;
    const titleMatch = heading && heading.outlineLevel >= 1 && heading.outlineLevel <= 9
      ? clean(heading.text) === clean(row.text) : undefined;
    const status = titleMatch === false || row.pageMatch === false ? 'failed'
      : titleMatch && row.pageMatch ? 'passed' : 'unknown';
    return { ...row, tableIndex: table.index, titleMatch, status };
  }));
  const patternChecks = expected.map((spec) => {
    const { text, page } = typeof spec === 'string' ? { text: spec } : spec;
    const matches = entries.filter((row) => clean(row.text) === clean(text));
    const numbers = matches.map((row) => row.displayedPageNumber);
    const status = !matches.length ? 'failed' : page === undefined || numbers.includes(page) ? 'passed'
      : numbers.includes(undefined) ? 'unknown' : 'failed';
    return { text, page, status, matches: matches.length };
  });
  const checks = verifyPageTargets ? [...patternChecks, ...entries] : patternChecks;
  const failed = (required && !tables.length) || entries.length < minEntries || checks.some((c) => c.status === 'failed');
  const unknown = checks.some((c) => c.status === 'unknown') || (verifyPageTargets && tables.some((t) => !t.entries.length || t.complete === false));
  return acceptanceResult(rule, failed ? 'failed' : unknown ? 'unknown' : 'passed', 'Checked displayed TOC rows and requested targets.', {
    tocCount: tables.length, entryCount: entries.length, patternChecks, entries,
  });
}

export function referenceRows(fields, types, manifest) {
  const targets = bookmarkIndex(manifest?.bookmarks);
  const wanted = new Set((types ?? ['REF', 'PAGEREF', 'NOTEREF']).map((t) => t.toUpperCase()));
  return fields.filter((field) => wanted.has(field.fieldType)).map((field) => {
    const name = field.target?.toLowerCase();
    const target = targets.get(name);
    const candidates = manifest?.fields?.filter((f) => f.fieldType === field.fieldType &&
      f.target?.toLowerCase() === name && f.result === field.cached && clean(f.code) === clean(field.instruction));
    const precise = candidates?.length === 1 ? candidates[0] : undefined;
    return {
      ...field, ...referencePage(field, target), page: precise?.page,
      targetFound: manifest && (target === null ? undefined : Boolean(target)),
      exact: precise && { index: precise.index, page: precise.page, result: precise.result, targetPage: target?.page,
        printedResult: precise.printedResult, complete: precise.complete },
    };
  });
}

export function checkReferences(rule, fields, manifest) {
  const args = rule.args;
  const checks = referenceRows(fields, args.types, manifest).map((row) => {
    const needsPage = row.fieldType === 'PAGEREF' && args.requirePageMatch !== false;
    const failed = !row.complete || !row.target || (args.requireListed && !row.listed) ||
      (args.requireCached !== false && !row.cached) || (!row.listed && row.targetFound === false) ||
      (needsPage && row.pageMatch === false);
    const unknown = !row.targetFound || manifest?.diagnostics?.fieldsBalanced === false || (needsPage && row.pageMatch === undefined);
    return { ...row, status: failed ? 'failed' : unknown ? 'unknown' : 'passed' };
  });
  const unresolved = checks.filter((c) => c.status === 'failed').length;
  const unknown = checks.filter((c) => c.status === 'unknown').length;
  const failed = unresolved > (args.maxUnresolved ?? 0) || (!checks.length && args.requireAny !== false);
  return acceptanceResult(rule, failed ? 'failed' : unknown ? 'unknown' : 'passed', 'Checked cached fields against bookmark targets.', {
    fields: checks, count: checks.length, unresolved, unknown,
  });
}
