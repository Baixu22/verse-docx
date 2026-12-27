import assert from 'node:assert/strict';
import { test } from 'node:test';
import { access, mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { bindDocument, runFile } from '../src/index.mjs';
import { fingerprint, requiresRenderedFile } from '../src/render-scope.mjs';

const pagination = (pageCount) => ({
  op: 'verse.acceptance', path: 'ok', expect: true,
  args: { rules: [{ id: 'page-count', kind: 'pagination', args: { pageCount, requireMappedBlocks: false } }] },
});

test('classifies exact checks and dependencies without deferring structural checks', () => {
  assert.equal(requiresRenderedFile(pagination(2), true), true);
  assert.equal(requiresRenderedFile({ op: 'verse.find', expectFrom: { op: 'verse.render' } }, true), true);
  assert.equal(requiresRenderedFile({ op: 'verse.find' }, true), false);
  assert.equal(requiresRenderedFile({ op: 'verse.acceptance', args: { rules: [{ kind: 'captions', args: { exact: false } }] } }, true), false);
});

test('only table checks that read the saved package wait for the candidate, as do equations', () => {
  const check = (kind, args) => ({ op: 'verse.acceptance', args: { rules: [{ id: kind, kind, args }] } });
  const headers = check('tableStructure', { items: [0, { tableOrdinal: 1, repeatHeaderRows: [0] }] });
  assert.equal(requiresRenderedFile(check('tableStructure', { items: [0, { tableOrdinal: 1, rows: 3 }] }), true), false);
  assert.equal(requiresRenderedFile(headers, true), true);
  assert.equal(requiresRenderedFile({ op: 'verse.find', expectFrom: headers }, true), true);
  assert.equal(requiresRenderedFile(check('equations', { min: 1 }), true), true);
});

test('live exact postconditions cannot mutate a document, and a read without a snapshot stays unknown', async () => {
  const doc = {
    capabilities: { get: async () => ({ operations: {} }) },
    extract: async () => ({ blocks: [] }),
    info: async () => ({ revision: 1 }),
    save: async () => assert.fail('Live handle must not be saved implicitly.'),
  };
  const run = await bindDocument({ describe: async () => ({ operations: [] }) }, doc);
  const stage = { op: 'verse.submissionCheck', path: 'ok', expect: true, args: {
    school: '示例', program: '示例', stage: ' 送审 ', stages: [{ stage: '送审', requiredRules: ['page-count'] }],
    sources: [{ source: '示例', edition: '1', clause: '1', stages: ['送审'], rules: pagination(2).args.rules }],
  } };
  await assert.rejects(run('edit', { version: '1', steps: [{ op: 'replace', args: {} }], after: [stage] }), { code: 'RENDER_SOURCE_MISSING' });
  await assert.rejects(run('edit', { version: '1', finalize: { tocPageNumbers: true }, after: [stage] }), { code: 'RENDER_SOURCE_MISSING' });
  await assert.rejects(run('edit', { version: '1', steps: [{ op: 'replace', args: {} }], after: [pagination(2)] }), { code: 'RENDER_SOURCE_MISSING' });
  const { result } = await run('audit', { checks: [pagination(2)] });
  assert.equal(result.unknown, 1);
  assert.equal(result.ok, false);
  assert.match(result.results[0].rules[0].evidence.code, /^(RENDER_SOURCE_MISSING|RENDERER_UNAVAILABLE)$/);
});

test('Word sees the saved two-page candidate and rejects the old count without changing the source', { skip: !process.env.VERSE_TEST_WORD }, async (t) => {
  const folder = await mkdtemp(join(tmpdir(), 'verse-page-test-'));
  t.after(() => rm(folder, { recursive: true, force: true }));
  const source = fileURLToPath(new URL('../../../.cache/verse-docx-fixtures/page-change.docx', import.meta.url));
  const original = await fingerprint(source);
  assert.equal((await runFile(source, 'audit', { checks: [pagination(1)] })).result.ok, true);
  const { version, result: { steps } } = await runFile(source, 'read', {
    op: 'verse.paragraphRepairPlan', args: { text: '段落二', patch: { flow: { pageBreakBefore: true } } },
  });
  const structural = { op: 'verse.find', args: { text: '段落二' }, path: 'total', expect: 1 };
  const rejected = join(folder, 'rejected.docx');
  await assert.rejects(runFile(source, 'edit', { version, steps, after: [structural, pagination(1)], output: rejected }), { code: 'REOPEN_FAILED' });
  await assert.rejects(access(rejected), { code: 'ENOENT' });
  const output = join(folder, 'published.docx');
  const saved = await runFile(source, 'edit', { version, steps, after: [structural, pagination(2)], output });
  assert.equal(saved.checks.ok, true);
  assert.equal(saved.version, await fingerprint(output));
  assert.equal(await fingerprint(source), original);
  const { result: manifest } = await runFile(output, 'read', { op: 'verse.render' });
  assert.equal(manifest.sourceSha256, saved.version);
  assert.equal(manifest.pageCount, 2);
});
