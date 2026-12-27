import test from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { runFile } from '../src/index.mjs';
import { fingerprint } from '../src/render-scope.mjs';
import { storyText } from '../src/package-evidence.mjs';
import { checkText } from '../src/acceptance-evidence.mjs';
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
