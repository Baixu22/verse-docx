import { fileURLToPath } from 'node:url';
import test from 'node:test';
import assert from 'node:assert/strict';
import { runFile } from '../src/index.mjs';
import { checkCaptions, checkCitations, checkNumbering } from '../src/numbering.mjs';
import { ruleArgs } from '../src/acceptance-contracts.mjs';

const rows = (...texts) => texts.map((text, nodeId) => ({ text, nodeId }));
const captions = { kind: 'captions', id: 'fig', args: { exact: false, items: [{ prefix: '图', contiguous: true }] } };
const citations = { kind: 'citationCoverage', id: 'refs', args: {} };

test('numeric coverage compares an entire caller-supplied bibliography and reports bad ranges and duplicates', () => {
  const sourceEntries = [{ key: 1, text: '甲 2023' }, { key: 2, text: '乙' }, { key: 3, text: '丙' }];
  const scan = (body, ...entries) => checkCitations({ ...citations, args: { sourceEntries } }, [],
    rows(body, '参考文献', ...entries));
  const good = ['[1] 甲   2023', '[2] 乙', '［3］丙'];
  assert.equal(scan('参见［1］–［3］、[1]', ...good).status, 'passed');
  const wrong = scan('文献[99]', ...good);
  assert.equal(wrong.status, 'failed');
  assert.deepEqual(wrong.evidence.missingReferences, [99]);
  assert.deepEqual(wrong.evidence.uncitedReferences, [1, 2, 3]);
  assert.deepEqual(scan('[1-3]', ...good, '[1] 甲 2023').evidence.duplicateReferences, [1]);
  for (const bad of ['[3-1]', '[1-9999999]', '[2', '[1,a]']) assert.equal(scan('[1-3]' + bad, ...good).status, 'unknown');
  const changed = scan('[1-3]', '[1] 错作者', ...good.slice(1));
  assert.equal(changed.status, 'failed');
  assert.deepEqual(changed.evidence.sources.mismatches, [{ key: 1, nodeId: 2, reason: 'text' }]);
  assert.equal(scan('[1-2]', ...good.slice(0, 2)).evidence.sources.mismatches[0].reason, 'absent');
  assert.equal(scan('[1-3]', ...good, '无法识别').status, 'unknown');
  for (const key of [0, 'alpha|2020', 1]) assert.throws(() => ruleArgs.citationCoverage.parse({
    sourceEntries: [...sourceEntries, { key, text: '甲' }],
  }));
});

test('grouped author-year keys must be unambiguous and match the supplied entries', () => {
  const sourceEntries = [{ key: 'Alpha|2020', text: 'Alpha (2020) One' }, { key: '王|2021a', text: '王（2021a）二' }];
  const args = ruleArgs.citationCoverage.parse({ style: 'authorYear', sourceEntries });
  const blocks = rows('（Alpha, 2020；王，2021a）', '参考文献', ...sourceEntries.map((s) => s.text));
  assert.equal(checkCitations({ ...citations, args }, [], blocks).status, 'passed');
  assert.equal(checkCitations({ ...citations, args }, [], [...blocks, blocks[2]]).status, 'failed');
  assert.equal(checkCitations({ ...citations, args: { ...args, authorYearCitationPattern: 'Alpha' } }, [], blocks).status, 'unknown');
});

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
