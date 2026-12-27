import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import xml from 'xml-js';
import { runFile } from '../src/index.mjs';
import { checkPaginationLayout } from '../src/pagination-layout.mjs';
import { fingerprint } from '../src/render-scope.mjs';

const rule = { kind: 'paginationLayout', id: 'table', args: {
  tables: [{ tableOrdinal: 0, spansPages: true, repeatHeaderWhenSplit: true }],
} };

test('span and leading header require independent, same-version Word and package evidence', () => {
  const tree = xml.xml2js('<document><body><tbl><tr><trPr><tblHeader/></trPr></tr><tr/></tbl></body></document>').elements[0];
  const pkg = { sourceSha256: 'v', missing: [], parts: new Map([['word/document.xml', tree]]) };
  const row = { tableOrdinal: 0, nestingLevel: 1, start: 5, end: 9, startPage: 1, endPage: 2,
    rowHeaders: [true, false], rowEvidenceComplete: true };
  const manifest = { exact: true, sourceSha256: 'v', pdf: { pages: 2 }, tables: [row] };
  const check = (patch, m = manifest) => checkPaginationLayout(rule, { ...m, tables: [{ ...row, ...patch }] }, pkg).status;
  assert.equal(check({}), 'passed');
  assert.equal(check({ endPage: 1 }), 'failed');
  assert.equal(check({ endPage: 3 }), 'unknown');
  assert.equal(check({ rowHeaders: [false, false] }), 'unknown');
  assert.equal(check({}, { ...manifest, sourceSha256: 'other' }), 'unknown');
  assert.equal(checkPaginationLayout(rule, undefined, pkg).status, 'unknown');
});

test('saved multi-page table and its second section are verified with Word; missing leading header fails', { skip: !process.env.VERSE_TEST_WORD, timeout: 240000 }, async (t) => {
  const source = new URL('../../../.cache/verse-docx-fixtures/advanced.docx', import.meta.url);
  const dir = await mkdtemp(join(tmpdir(), 'verse-long-table-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const files = unzipSync(await readFile(source));
  const document = new TextDecoder().decode(files['word/document.xml']);
  const rows = document.match(/<w:tr>.*?<\/w:tr>/gsu);
  assert.equal(rows?.length, 3);
  assert.match(rows[0], /<w:tblHeader\s*\/>/u);
  const tall = document.replace('</w:tbl>', rows[1].repeat(85) + '</w:tbl>');
  const withSection = tall.replace('</w:tbl>', '</w:tbl><w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr></w:p>');
  assert.notEqual(withSection, tall);
  const read = async (label, text) => {
    const file = join(dir, label + '.docx');
    await writeFile(file, zipSync({ ...files, 'word/document.xml': new TextEncoder().encode(text) }));
    const before = await fingerprint(file);
    const { result } = await runFile(file, 'read', { op: 'verse.acceptance', args: { rules: [rule] } });
    assert.equal(await fingerprint(file), before);
    return { file, result: result.results[0] };
  };
  const good = await read('good', withSection);
  assert.equal(good.result.status, 'passed', JSON.stringify(good.result));
  const check = good.result.evidence.checks[0];
  assert.equal(check.startPage, 1);
  assert.ok(check.endPage > 1);
  const bad = await read('bad', withSection.replace(/<w:tblHeader\s*\/>/u, ''));
  assert.equal(bad.result.status, 'failed', JSON.stringify(bad.result));
  const { result } = await runFile(good.file, 'read', { op: 'verse.acceptance', args: { rules: [
    { id: 'section', kind: 'paginationLayout', args: { sections: [{ sectionIndex: 1, startPage: check.endPage + 1 }] } },
    { id: 'wrong', kind: 'paginationLayout', args: { sections: [{ sectionIndex: 1, startPage: 1 }] } },
  ] } });
  assert.deepEqual(result.results.map((r) => r.status), ['passed', 'failed'], JSON.stringify(result));
});
