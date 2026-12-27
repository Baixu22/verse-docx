import test from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { runFile } from '../src/index.mjs';
const fixture = (name) => fileURLToPath(new URL('../../../.cache/verse-docx-fixtures/' + name + '.docx', import.meta.url));
const word = { skip: !process.env.VERSE_TEST_WORD };
const temp = async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'plan-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  return dir;
};
const read = (file, view, args = {}) => runFile(file, 'read', { op: 'verse.' + view, args });
const check = (view, args, path, expect) => ({ op: 'verse.' + view, args, path, expect });

test('anchored description replacement preserves the SEQ and converges after reopen', word, async (t) => {
  const file = fileURLToPath(new URL('../../docs/public/fixtures/word-compatibility/9-09-captions.docx', import.meta.url));
  const output = join(await temp(t), 'caption.docx');
  const args = { label: 'Figure', offset: 1, limit: 1, patch: { text: 'revised figure description' } };
  const { version, result: { steps } } = await read(file, 'captionRepairPlan', args);
  const query = { label: 'Figure' };
  const before = (await read(file, 'captions', query)).result.items[1];
  await runFile(file, 'edit', { version, steps, output, after: ['numberText', 'instruction', 'text'].map((key) =>
    check('captions', query, 'items.1.' + key, key === 'text' ? args.patch.text : before[key])) });
  assert.equal((await read(output, 'captionRepairPlan', args)).result.generated, 0);
});

test('description is read back instead of the Picture placeholder', word, async (t) => {
  const file = fixture('more'), output = join(await temp(t), 'media.docx');
  const page = (await read(file, 'mediaRepairPlan', { offset: 1, limit: 1 })).result;
  assert.equal(page.steps.length, 1);
  const { version, result: { steps } } = await read(file, 'mediaRepairPlan');
  assert.equal(steps.length, 2);
  assert.deepEqual(steps[1], page.steps[0]);
  await runFile(file, 'edit', { version, output, steps, after: steps.map((step, i) =>
    check('media', { includeData: true }, 'items.' + i + '.description', step.args.description)) });
  assert.equal((await read(output, 'mediaRepairPlan')).result.generated, 0);
});

test('101 paragraphs in three revision-bound batches, never splitting an object', word, async (t) => {
  const dir = await temp(t);
  let file = fixture('long');
  const args = { text: '待排版', patch: { alignment: 'center', styleId: 'Heading1' } };
  const visited = new Set();
  for (const count of [100, 100, 2, 0]) {
    const { version, result } = await read(file, 'paragraphRepairPlan', args);
    assert.equal(result.generated, count, JSON.stringify(result.evidence.slice(0, 2)));
    if (!count) break;
    if (!args.previousSignature) await assert.rejects(read(file, 'paragraphRepairPlan', { ...args, previousSignature: result.signature }), { code: 'NO_PROGRESS' });
    args.previousSignature = result.signature;
    const output = join(dir, 'b' + visited.size + '.docx');
    for (const { text } of result.evidence) { assert.ok(!visited.has(text)); visited.add(text); }
    const filter = { styleId: 'Heading1', text: args.text };
    await runFile(file, 'edit', { version, output, steps: result.steps, after: [
      check('paragraphs', filter, 'total', visited.size),
      { ...check('paragraphs', filter, 'items.*.direct.alignment', 'center'), compare: 'every' },
    ] });
    file = output;
  }
  assert.equal(visited.size, 101);
});
