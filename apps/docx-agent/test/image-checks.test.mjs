import test from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { runFile } from '../src/index.mjs';
import { attachAnchors } from '../src/renderer.mjs';
import { checkImages } from '../src/image-checks.mjs';

const rules = [{ id: 'a', kind: 'imageAnchors', args: { requireCaptionBelow: true } },
  { id: 'b', kind: 'mediaAccessibility', args: { requireCaptionBelow: true, requireAlt: false } }];
function compare(indices, captions, topPt) {
  const images = indices.map((paragraphIndex, index) => ({ index, paragraphIndex, kind: 'inline', page: 1, topPt, heightPt: 12 }));
  attachAnchors({ images }, captions.map((paragraphIndex) => ({ paragraphIndex, nodeId: String(paragraphIndex), text: '图1 示例', page: 1, topPt: 60 })));
  return rules.map((rule, i) => checkImages(rule, i ? images.map((exact) => ({ exact })) : images, true).status);
}

test('missing coordinates, ambiguous captions and reused captions stay unknown', () => {
  for (const args of [[[1], [2], null], [[2], [1, 3], 1], [[1, 3], [2], 1]])
    assert.deepEqual(compare(...args), ['unknown', 'unknown']);
  assert.deepEqual(compare([1, 3], [2, 4], 30), ['passed', 'passed']);
  assert.deepEqual(compare([2], [1], 70), ['failed', 'failed']);
});

test('Word maps half-open anchors and both checks agree for one above and two below', { skip: !process.env.VERSE_TEST_WORD }, async () => {
  for (const [name, expected, indices] of [['above', 'failed', [2]], ['more', 'passed', [17, 19]]]) {
    const source = fileURLToPath(new URL('../../../.cache/verse-docx-fixtures/' + name + '.docx', import.meta.url));
    const { result } = await runFile(source, 'read', { op: 'verse.acceptance', args: { rules } });
    assert.deepEqual(result.results.map((r) => r.status), [expected, expected], JSON.stringify(result));
    for (const r of result.results) assert.deepEqual(r.evidence.images.map((im) => im.exact.paragraphIndex), indices);
  }
});
