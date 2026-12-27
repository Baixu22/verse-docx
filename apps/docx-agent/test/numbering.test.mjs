import { fileURLToPath } from 'node:url';
import test from 'node:test';
import assert from 'node:assert/strict';
import { runFile } from '../src/index.mjs';
import { checkCaptions, checkCitations, checkNumbering } from '../src/numbering.mjs';

const rows = (...texts) => texts.map((text, nodeId) => ({ text, nodeId }));
const captions = { kind: 'captions', id: 'fig', args: { exact: false, items: [{ prefix: '图', contiguous: true }] } };
const citations = { kind: 'citationCoverage', id: 'refs', args: {} };

test('caption gaps cannot be filled by mentions or references to another chapter', () => {
  const scan = (...texts) => checkCaptions(captions, rows(...texts));
  assert.equal(scan('图1-1 一', '图1-2 二', '图2-1 三', '图A-1 附录').status, 'passed');
  assert.equal(scan('图1-1 一', '见图1-2', '图1-3 三').status, 'failed');
  assert.equal(scan('图1-1 一', '图1-1 二').status, 'failed');
  assert.equal(scan('见图1-1').status, 'unknown');
});

test('body and bibliography are independent and incomplete fields never prove coverage', () => {
  const blocks = rows('文献[1,3-4]', '参考文献', '[1] 甲', '[2] 乙', '致谢', '[3]');
  assert.deepEqual(checkCitations(citations, [], blocks).evidence.missingReferences, [3, 4]);
  assert.equal(checkCitations(citations, [], rows('文献[1]', '参考文献', '[1] 甲')).status, 'passed');
  assert.equal(checkNumbering({ args: { contiguous: true, end: 2 } }, rows('[1]', '参考文献', '[2]')).status, 'failed');
  for (const field of [{ fieldType: 'CITATION' }, { fieldType: 'REF', target: '_RefCit10', cached: '?', complete: true }])
    assert.equal(checkCitations(citations, [{ ...field, instruction: '' }], blocks).status, 'unknown');
});

test('author-year citations compare first-author and year keys and expose missing evidence', () => {
  const authorYear = { ...citations, args: { style: 'authorYear' } };
  const good = rows('Prior work (Alpha, 2020) supports this result.', '参考文献', 'Alpha, A. (2020). First.', 'Beta, B. (2021). Second.');
  const accepted = checkCitations({ ...authorYear, args: { ...authorYear.args, requireAllReferenced: false } }, [], good);
  assert.equal(accepted.status, 'passed', JSON.stringify(accepted));
  assert.deepEqual(accepted.evidence.cited, ['alpha|2020']);
  assert.deepEqual(accepted.evidence.uncitedReferences, ['beta|2021']);
  assert.equal(checkCitations(authorYear, [], good).status, 'failed');
  const missingEntry = checkCitations(authorYear, [], rows('Prior work (Gamma, 2022).', '参考文献', 'Alpha, A. (2020). First.'));
  assert.equal(missingEntry.status, 'failed');
  const incomplete = checkCitations(authorYear, [], rows('Prior work (Alpha, 2020).', 'Alpha, A. (2020). First.'));
  assert.equal(incomplete.status, 'unknown');
  const unparsedReference = checkCitations({ ...authorYear, args: { ...authorYear.args, requireAllReferenced: false } }, [],
    rows('Prior work (Alpha, 2020).', '参考文献', 'Alpha, A. (2020). First.', 'Unrecognized formatting here.'));
  assert.equal(unparsedReference.status, 'unknown');
});

test('SDK reads bracketed fields and isolates captions in thesis samples', { skip: !process.env.VERSE_TEST_WORD }, async () => {
  const check = async (name, rules) => (await runFile(fileURLToPath(new URL('../../../.cache/verse-docx-fixtures/' + name + '.docx', import.meta.url)),
    'read', { op: 'verse.acceptance', args: { rules } })).result.results;
  const [refs] = await check('more', [citations]);
  assert.equal(refs.status, 'failed', JSON.stringify(refs));
  assert.deepEqual(refs.evidence.missingReferences, [10]);
  assert.deepEqual(refs.evidence.uncitedReferences, [11]);
  const bad = await check('traps', [captions, citations]);
  assert.deepEqual(bad.map((r) => r.status), ['failed', 'failed'], JSON.stringify(bad));
  const good = await check('valid-captions', [captions, { ...captions, id: 'word', args: { ...captions.args, exact: true } }]);
  assert.deepEqual(good.map((r) => r.status), ['passed', 'passed'], JSON.stringify(good));
});
