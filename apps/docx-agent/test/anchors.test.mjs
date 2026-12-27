import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { bindDocument, runFile } from '../src/index.mjs';

const replace = (anchor, text) => ({ op: 'replace', anchor, args: { text } });
const anchor = (text, start, blockId = 'p') => ({ blockId, start, text });
const find = (text) => ({ op: 'verse.find', args: { text }, path: 'total', expect: 1 });
const plan = (steps, text = 'Y') => ({ version: '0', steps, after: [find(text)] });
const expand = replace(anchor('甲X', 0), '甲X甲X');
const second = replace(anchor('X', 3), 'Y');

async function fixture({ initial = '甲X乙X丙', adjust = (text) => text, peer = false } = {}) {
  const client = {
    describe: async () => ({ operations: [{ id: 'doc.replace', mutates: true }] }),
    describeCommand: async () => ({ operation: { id: 'doc.replace', params:
      ['text', 'changeMode', 'target', 'expectedText'].map((name) => ({ name })) } }),
  };
  const writes = [];
  let value = initial, revision = 0;
  const doc = {
    capabilities: { get: async () => ({ operations: { replace: { available: true } } }) },
    info: async () => ({ revision: String(revision) }),
    query: { match: async ({ select, limit, offset = 0 }) => {
      const hits = [...value.matchAll(new RegExp(select.pattern, 'gu'))];
      const items = hits.slice(offset, offset + limit).map(({ 0: text, index: start }) => {
        const end = start + text.length;
        return { blocks: [{ blockId: 'p', text, range: { start, end } }], target: {
          kind: 'selection', start: { blockId: 'p', offset: start }, end: { blockId: 'p', offset: end },
        } };
      });
      return { total: hits.length, items, page: { offset, returned: items.length } };
    } },
    replace: async ({ target, text, expectedText, expectedRevision }) => {
      const { start, end } = target;
      assert.equal(expectedRevision, String(revision));
      assert.equal(value.slice(start.offset, end.offset), expectedText);
      writes.push(start.offset);
      value = adjust(value.slice(0, start.offset) + text + value.slice(end.offset));
      const document = { revision: String(++revision) };
      if (peer) revision++;
      return { document, success: true };
    },
  };
  return { run: await bindDocument(client, doc), writes, value: () => value };
}

test('base selections follow non-overlapping replacements in either order, in UTF-16 units', async () => {
  for (const [steps, expected, positions] of [
    [[expand, second], '甲X甲X乙Y丙', [0, 5]],
    [[second, expand], '甲X甲X乙Y丙', [3, 0]],
    [[replace(anchor('甲X', 0), '📘X'), second], '📘X乙Y丙', [0, 4]],
    [[replace(anchor('甲X', 0), '甲'), second], '甲乙Y丙', [0, 2]],
    [[expand, replace(anchor('乙', 2), '乙乙'), second], '甲X甲X乙乙Y丙', [0, 4, 6]],
  ]) {
    const { run, writes, value } = await fixture();
    await run('edit', plan(steps));
    assert.equal(value(), expected);
    assert.deepEqual(writes, positions);
  }
});

test('later ambiguous, overlapping and fabricated targets are rejected before step zero', async () => {
  for (const [next, code] of [
    [replace({ text: 'X' }, 'Y'), 'AMBIGUOUS_TARGET'],
    [replace(anchor('X', 1), 'Y'), 'OVERLAPPING_TARGET'],
    [replace(anchor('甲X甲X', 0), 'Y'), 'TARGET_MISSING'],
  ]) {
    const { run, writes } = await fixture();
    await assert.rejects(run('edit', plan([expand, next])), (e) =>
      e.code === code && e.details.step === 1 && e.details.applied.length === 0);
    assert.deepEqual(writes, []);
  }
});

test('unexpected context or a peer revision stops at the applied prefix without blind replay', async () => {
  for (const peer of [false, true]) {
    const { run, writes } = await fixture({ adjust: (value) => value.replace('丙', '丁'), peer });
    const request = plan([expand, second]);
    await assert.rejects(run('edit', request), (e) =>
      e.code === (peer ? 'STALE_REVISION' : 'ANCHOR_CONTEXT_CHANGED') && e.details.applied.length === 1);
    await assert.rejects(run('edit', request), { code: 'STALE_REVISION' });
    assert.deepEqual(writes, [0]);
  }
});

test('file mode publishes the original second X even with a weak postcondition and leaves the source intact', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'verse-anchor-'));
  t.after(() => rm(dir, { recursive: true, force: true, maxRetries: 3 }));
  const source = join(dir, 'source.docx'), output = join(dir, 'candidate.docx');
  const text = '甲X乙X丙';
  const { version } = await runFile(null, 'edit', {
    version: 'new', output: source, steps: [{ op: 'create.paragraph', args: { text } }], after: [find(text)],
  });
  const bytes = await readFile(source);
  const { result } = await runFile(source, 'read', { op: 'verse.find', args: { text: 'X' } });
  const [a, b] = result.items.map((hit) => hit.anchor);
  const first = replace({ ...a, start: 0, text: '甲X' }, '甲X甲X');
  await assert.rejects(runFile(source, 'edit', {
    ...plan([first, replace(a, 'Y')]), version, output,
  }), { code: 'OVERLAPPING_TARGET' });
  assert.deepEqual(await readdir(dir), ['source.docx']);
  const response = await runFile(source, 'edit', { ...plan([first, replace(b, 'Y')]), version, output });
  assert.equal(response.status, 'saved');
  assert.deepEqual(await readFile(source), bytes);
  const reopened = await runFile(output, 'audit', { checks: [find('甲X甲X乙Y丙')] });
  assert.equal(reopened.result.ok, true);
});
