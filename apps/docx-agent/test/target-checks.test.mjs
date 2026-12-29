import assert from 'node:assert/strict';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { runFile } from '../src/index.mjs';
import { checkReferences, checkToc } from '../src/target-checks.mjs';

const target = { name: 'Title', story: '1', start: 120, paragraphIndex: 5, page: 7, adjustedPage: 4 };
const manifest = {
  bookmarks: [target], paragraphs: [{ paragraphIndex: 5, text: 'Abstract', outlineLevel: 1 }],
  toc: [{ start: 1, end: 100, entries: [{ targets: ['title'], text: 'Abstract', pageNumber: 'iv' }] }],
};

test('TOC compares every linked heading, ignoring the physical page when numbering restarts', () => {
  const rule = { kind: 'toc', args: { verifyPageTargets: true } };
  const check = (patch) => checkToc(rule, { ...manifest, ...patch }).status;
  assert.equal(check({}), 'passed');
  assert.equal(check({ bookmarks: [] }), 'unknown');
  assert.equal(check({ bookmarks: [{ ...target, start: 9 }] }), 'unknown');
  assert.equal(check({ paragraphs: [{ paragraphIndex: 5, text: 'Other', outlineLevel: 2 }] }), 'failed');
  assert.equal(check({ bookmarks: [{ ...target, adjustedPage: 7 }] }), 'failed');
});

test('PAGEREF uses each saved result and rejects a stale cache even for a listed target', () => {
  const row = { fieldType: 'PAGEREF', target: 'Title', complete: true, listed: true, cached: 'IV' };
  const check = (...rows) => checkReferences({ args: {} }, rows, manifest).status;
  assert.equal(check(row), 'passed');
  assert.equal(check(row, { ...row, cached: '99' }), 'failed');
  assert.equal(check({ ...row, cached: 'above', instruction: 'PAGEREF Title \\p' }), 'unknown');
  assert.equal(check({ ...row, cached: 'IIII' }), 'unknown');
});

for (const engine of ['word', 'libreoffice']) test(engine + ' distinguishes five TOC rows from TC fields and detects cached 99 against page 1', {
  skip: !(engine === 'word' ? process.env.VERSE_TEST_WORD : process.env.VERSE_TEST_LIBREOFFICE), timeout: 240000,
}, async () => {
  const check = async (name, kind, args) => {
    const file = fileURLToPath(new URL(name, import.meta.url));
    return (await runFile(file, 'read', { op: 'verse.acceptance', args: { engine, evidenceMode: 'full', rules: [{ id: kind, kind, args }] } })).result.results[0];
  };
  const refs = await check('../../../.cache/verse-docx-fixtures/wrong-page.docx', 'crossReferences', { requireListed: true });
  assert.equal(refs.status, 'failed', JSON.stringify(refs));
  assert.equal(refs.evidence.fields[0].targetPage, 1);
  assert.equal(refs.evidence.fields[0].displayedPageNumber, 99);
  if (engine === 'libreoffice') assert.equal(refs.evidence.fields[0].exact.printedResult, '1');
  const toc = await check('../../docs/public/fixtures/word-compatibility/9-05-table-of-contents.docx', 'toc', { verifyPageTargets: true });
  assert.equal(toc.evidence.entryCount, 5, JSON.stringify(toc));
  assert.deepEqual(toc.evidence.entries.map((e) => e.status), ['passed', 'passed', 'passed', 'passed', 'unknown']);
  assert.equal(toc.status, 'unknown');
});
