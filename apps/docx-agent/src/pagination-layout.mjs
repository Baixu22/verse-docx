import { acceptanceResult } from './acceptance-evidence.mjs';
import { attr, child, children, descendants } from './package-evidence.mjs';

const on = (el) => !!el && !['0', 'false', 'off'].includes(String(attr(el, 'val')).toLowerCase());

export function checkPaginationLayout(rule, manifest, pkg) {
  if (!manifest?.exact || !manifest.sourceSha256 || (rule.args.tables && manifest.sourceSha256 !== pkg?.sourceSha256))
    return acceptanceResult(rule, 'unknown', 'Exact evidence for this stored version is unavailable.');
  const checks = [];
  const pages = manifest.pdf?.pages;
  const valid = ({ startPage, endPage } = {}) => Number.isInteger(pages) && Number.isInteger(startPage) &&
    Number.isInteger(endPage) && startPage > 0 && startPage <= endPage && endPage <= pages;
  const tables = manifest.tables ?? [];
  const xmlTables = descendants(child(pkg?.parts.get('word/document.xml'), 'body'), 'tbl');
  const nested = xmlTables.some((table) => descendants(table, 'tbl').length > 0);
  const tableMap = pkg && !pkg.missing.includes('word/document.xml') && !nested && tables.length === xmlTables.length &&
    tables.every((table, i) => table.tableOrdinal === i && table.nestingLevel === 1 && (!i || tables[i - 1].end <= table.start));
  for (const { tableOrdinal, spansPages, repeatHeaderWhenSplit } of rule.args.tables ?? []) {
    const table = tableMap ? tables[tableOrdinal] : undefined;
    const check = { tableOrdinal, status: 'unknown' };
    if (tableMap && !table) check.status = 'failed';
    if (valid(table)) {
      check.startPage = table.startPage;
      check.endPage = table.endPage;
      check.spansPages = table.endPage > table.startPage;
      if (spansPages !== undefined && spansPages !== check.spansPages) check.status = 'failed';
      else if (!repeatHeaderWhenSplit || !check.spansPages) check.status = 'passed';
      else {
        const headers = children(xmlTables[tableOrdinal], 'tr').map((row) => on(child(child(row, 'trPr'), 'tblHeader')));
        const word = table.rowHeaders;
        if (table.rowEvidenceComplete && headers.length && Array.isArray(word) &&
            word.length === headers.length && word.every((value, i) => value === headers[i])) {
          const firstBody = headers.indexOf(false);
          check.headerRows = firstBody === -1 ? headers.length : firstBody;
          check.status = firstBody > 0 && !headers.slice(firstBody).some(Boolean) ? 'passed' : 'failed';
        }
      }
    }
    checks.push(check);
  }
  for (const { sectionIndex, startPage, endPage } of rule.args.sections ?? []) {
    const actual = manifest.sections?.find((row) => row.index === sectionIndex + 1);
    const status = !valid(actual) ? 'unknown'
      : (startPage === undefined || startPage === actual.startPage) && (endPage === undefined || endPage === actual.endPage) ? 'passed' : 'failed';
    checks.push({ sectionIndex, status, startPage: actual?.startPage, endPage: actual?.endPage, startKind: actual?.startKind });
  }
  const status = checks.some((row) => row.status === 'failed') ? 'failed' : checks.length && checks.every((row) => row.status === 'passed') ? 'passed' : 'unknown';
  return acceptanceResult(rule, status, 'Checked Word page spans and stored repeating-header configuration; this is not visual verification of every repeated row.', {
    sourceSha256: manifest.sourceSha256, checks,
  });
}
