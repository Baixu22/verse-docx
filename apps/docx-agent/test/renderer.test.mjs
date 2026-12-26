import test from 'node:test';
import assert from 'node:assert/strict';
import { parseCaptionText } from '../src/renderer.mjs';

test('caption parsing keeps localized and compound numbering without a template', () => {
  assert.deepEqual(parseCaptionText('图 1　系统总体架构'), {
    prefix: '图',
    numberText: '1',
    number: 1,
    kind: 'figure',
  });
  assert.deepEqual(parseCaptionText('表 3-1　测试结果'), {
    prefix: '表',
    numberText: '3-1',
    number: undefined,
    kind: 'table',
  });
  assert.deepEqual(parseCaptionText('Fig. 2.4 Results'), {
    prefix: 'Fig',
    numberText: '2.4',
    number: undefined,
    kind: 'figure',
  });
  assert.equal(parseCaptionText('第二章 研究方法'), undefined);
});
