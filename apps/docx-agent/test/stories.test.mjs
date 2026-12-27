import test from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { runFile } from '../src/index.mjs';
import { fingerprint } from '../src/render-scope.mjs';
import { storyText } from '../src/package-evidence.mjs';
import { checkText } from '../src/acceptance-evidence.mjs';
import { checkBlindReview } from '../src/blind-review.mjs';
import xml from 'xml-js';

const rule = (id, regions, signed = false, name = '仅页眉含姓名标记') => ({ kind: 'requiredText', id,
  args: { scope: 'document', regions, patterns: signed ? [name] : [{ text: name, min: 0, max: 0 }] } });

test('split runs, authors and metadata are scanned independently and missing parts stay visible', () => {
  const parts = new Map([['word/comments.xml', '<comments><comment author="张三"><p><r><t>李</t></r><r><t>四</t></r></p></comment></comments>'],
    ['docProps/core.xml', '<properties><creator>作者甲</creator></properties>']].map(([key, value]) => [key, xml.xml2js(value).elements[0]]));
  for (const [name, expected] of [['张三', 'failed'], ['李四', 'failed'], ['作者甲', 'failed'], ['其他', 'unknown']]) {
    const { blocks, coverage } = storyText({ parts, missing: ['word/footer1.xml'] });
    assert.equal(checkText(rule('blind', undefined, false, name), blocks, coverage).status, expected);
  }
});

test('a header-only marker fails blind review and passes the signed rule without editing', { skip: !process.env.VERSE_TEST_WORD }, async () => {
  const file = fileURLToPath(new URL('../../../.cache/verse-docx-fixtures/more.docx', import.meta.url));
  const before = await fingerprint(file);
  const { result } = await runFile(file, 'read', { op: 'verse.acceptance', args: { rules: [
    rule('blind'), rule('signed', ['headers'], true), rule('body', ['body']),
  ] } });
  assert.deepEqual(result.results.map((r) => r.status), ['failed', 'passed', 'passed'], JSON.stringify(result));
  assert.match(result.results[0].evidence.checks[0].nodes[0], /header1.xml/);
  assert.equal(await fingerprint(file), before);
});

test('blind-review evidence omits matched values and reports uninspected media as unknown', () => {
  const entries = {
    '[Content_Types].xml': '<Types/>', '_rels/.rels': '<Relationships/>',
    'word/document.xml': '<document><body><p><r><t>Normal</t></r></p></body></document>',
    'word/header1.xml': '<hdr><p><r><t>特定</t></r><r><t>标记甲</t></r></p></hdr>',
    'docProps/core.xml': '<properties><creator>other</creator></properties>',
  };
  const pack = (extra = {}) => {
    const parts = new Map(Object.entries({ ...entries, ...extra }).map(([p, source]) => [p, xml.xml2js(source).elements[0]]));
    return { parts, names: new Set(parts.keys()), missing: [], sourceSha256: 'v' };
  };
  const blind = { kind: 'blindReview', id: 'blind', args: { identities: ['特定标记甲'] } };
  const leaked = checkBlindReview(blind, pack());
  assert.equal(leaked.status, 'failed');
  assert.equal(JSON.stringify(leaked).includes('特定标记甲'), false);
  const clean = pack({ 'word/header1.xml': '<hdr/>' });
  assert.equal(checkBlindReview(blind, clean).status, 'passed');
  clean.names.add('word/media/image1.png');
  assert.equal(checkBlindReview(blind, clean).status, 'unknown');
  assert.equal(checkBlindReview(blind, pack({ 'word/header1.xml': '<hdr><p>【待填】</p></hdr>' })).evidence.examples[0].type, 'placeholder');
  assert.equal(checkBlindReview(blind, pack({ 'word/header1.xml': '<hdr><p>ＴＯＤＯ</p></hdr>' })).status, 'failed');
});

test('signed stage can pass while the same immutable file fails known-identity blind review', { skip: !process.env.VERSE_TEST_WORD }, async () => {
  const file = fileURLToPath(new URL('../../../.cache/verse-docx-fixtures/more.docx', import.meta.url));
  const before = await fingerprint(file);
  const args = {
    school: 'Synthetic', program: 'Synthetic', stages: [{ stage: 'blind', requiredRules: ['blind'] }, { stage: 'signed', requiredRules: ['signed'] }],
    sources: [
      { source: 'Test policy', edition: '1', clause: 'A', stages: ['blind'], rules: [
        { id: 'blind', kind: 'blindReview', args: { identities: ['仅页眉含姓名标记'] } },
      ] },
      { source: 'Test policy', edition: '1', clause: 'B', stages: ['signed'], rules: [rule('signed', ['headers'], true)] },
    ],
  };
  for (const [stage, status] of [['blind', 'failed'], ['signed', 'passed']]) {
    const { result, version } = await runFile(file, 'read', { op: 'verse.submissionCheck', args: { ...args, stage } });
    assert.equal(version, before);
    assert.equal(result.required[0].status, status, JSON.stringify(result));
    assert.equal(result.ok, status === 'passed');
  }
  assert.equal(await fingerprint(file), before);
});
