import { test } from 'node:test';
import assert from 'node:assert/strict';
import { audit, select } from '../src/audit.mjs';
import { encode } from '../src/transport.mjs';
import { bindDocument } from '../src/index.mjs';
import { selectionRuns } from '../src/selection.mjs';

test('mixed selections respect grapheme boundaries and retain unexplained evidence as unknown', async () => {
  const text = '👩🏽‍💻文';
  const start = 7;
  const end = start + text.length;
  const blockId = 'paragraph';
  const target = { kind: 'selection', start: { blockId, offset: start }, end: { blockId, offset: end } };
  const block = { text, range: { start, end }, blockId };
  const observed = [];
  let contrast = true;
  const doc = {
    format: {
      readSelection: async ({ target }) => {
        const a = target.start.offset,
          b = target.end.offset;
        observed.push([a, b]);
        return {
          properties: {
            bold: a === start && b === end ? { state: 'mixed' } : { state: 'uniform', value: contrast && a === start },
          },
        };
      },
    },
  };
  const parts = await selectionRuns(doc, target, block, ['bold']);
  assert.deepEqual(observed, [
    [start, end],
    [start, end - 1],
    [end - 1, end],
  ]);
  assert.deepEqual(
    parts.map((p) => p.values.bold),
    [true, false],
  );
  contrast = false;
  const [unknown] = await selectionRuns(doc, target, block, ['bold']);
  assert.equal(unknown.reason, 'MIXED_UNRESOLVED');
  assert.equal(unknown.values.bold, undefined);
  const result = await audit(
    async () => ({ missing: 1, total: 0, items: [] }),
    [{ op: 'verse.ranges', args: { where: { bold: true } }, path: 'total', compare: 'eq', expect: 0 }],
  );
  assert.equal(result.unknown, 1);
  assert.equal(result.results[0].error.code, 'INCOMPLETE_FORMAT');
});

test('collection comparisons follow both sides past the initial page', async () => {
  const read = async ({ args: { offset = 0, limit = 10, column } }) => {
    const rows = Array.from({ length: 101 }, (_, i) => ({ text: i === 100 && column === 1 ? 'different' : 'same' }));
    return {
      total: rows.length,
      items: rows.slice(offset, offset + limit),
      next: offset + limit < rows.length ? offset + limit : undefined,
    };
  };
  const query = (column) => ({ op: 'verse.table', args: { column }, path: 'items.*.text' });
  const result = await audit(read, [{ ...query(0), compare: 'eq', expectFrom: query(1) }]);
  assert.equal(result.failed, 1);
  const [finding] = result.results;
  assert.equal(finding.observed, 101);
  assert.equal(finding.mismatches, 1);
  assert.equal(finding.examples[0].index, 100);
  assert.equal(finding.examples[0].expect, 'different');
  assert.equal(finding.actual, undefined);
});

test('a missing field, empty array or incomplete projection cannot certify a document', async () => {
  const args = {};
  const check = { op: 'verse.profile', path: 'items.*.size', expect: 12, compare: 'every', args };
  const items = [{ size: 12 }, { size: 12 }];
  for (const evidence of [
    { items: [] },
    { items: [{}] },
    { items, missing: 1 },
    { items, unresolvedPages: 1 },
    { items, next: 2 },
    { items, total: 3 },
  ]) {
    const result = await audit(async () => ({ total: evidence.items.length, ...evidence }), [check]);
    assert.equal(result.ok, false);
    assert.equal(result.unknown, 1);
  }
  assert.equal((await audit(async () => ({ items, total: items.length }), [check])).ok, true);
});

test('every locates an anomaly beyond the first page without returning the full column', async () => {
  const rows = Array.from({ length: 202 }, (_, row) => ({
    row,
    column: 3,
    blockId: String(row),
    text: row === 201 ? 'B' : 'A',
  }));
  const read = async ({ args: { offset, limit } }) => {
    const items = rows.slice(offset, offset + limit);
    return { items, total: rows.length, next: offset + limit < rows.length ? offset + limit : undefined };
  };
  const check = { op: 'verse.table', args: { nodeId: 'table' }, compare: 'every', path: 'items.*.text', expect: 'A' };
  const {
    results: [finding],
  } = await audit(read, [check]);
  assert.equal(finding.observed, 202);
  assert.equal(finding.mismatches, 1);
  assert.equal(finding.examples[0].row, 201);
  assert.equal(finding.examples[0].actual, 'B');
  assert.equal(finding.actual, undefined);
});

test('audit caches repeated reads within a pass and compares typed values before output projection', async () => {
  let calls = 0;
  const data = { number: 10.51, large: 'a'.repeat(20000) + 'target', values: [1, 2] };
  const read = async () => {
    calls++;
    return data;
  };
  const checks = [
    { path: 'number', compare: 'eq', expect: 10.5, tolerance: 0.02 },
    { path: 'number', compare: 'gte', expect: 9 },
    { path: 'large', compare: 'contains', expect: 'target' },
    { path: 'values.*', compare: 'eq', expect: [1, 2] },
    { path: 'number', compare: 'eq', expect: '10.51' },
    { path: 'absent', compare: 'eq', expect: 0 },
  ].map((c) => ({ op: 'read', args: {}, ...c }));
  const result = await audit(read, checks);
  assert.equal(calls, 1);
  assert.equal(result.passed, 4);
  assert.equal(result.failed, 1);
  assert.equal(result.unknown, 1);
  assert.equal(result.results.length, 2);
  assert.equal(JSON.parse(encode({ result: data })).truncated, true);
  assert.throws(() => select({}, 'constructor.name'), { code: 'MISSING_VALUE' });
});

test('a nested SDK failure stops a plan and reports the applied prefix', async () => {
  const called = [];
  const client = {
    describe: async () => ({ operations: [{ id: 'doc.replace', mutates: true }] }),
    describeCommand: async () => ({ operation: { id: 'doc.replace', params: [] } }),
  };
  const doc = {
    capabilities: { get: async () => ({ operations: { replace: { available: true } } }) },
    info: async () => ({ revision: String(called.length) }),
    query: { match: async () => ({}) },
    replace: async ({ expectedRevision }) => {
      called.push(expectedRevision);
      return called.length === 1
        ? { receipt: { success: true } }
        : { receipt: { success: false, failure: { code: 'STALE_REVISION', message: 'Conflict' } } };
    },
  };
  const run = await bindDocument(client, doc);
  const plan = {
    version: '0',
    steps: [{ op: 'replace' }],
    after: [
      { op: 'verse.table', args: { nodeId: 'input' }, bind: { nodeId: '0.table.nodeId' }, path: 'total', expect: 1 },
    ],
  };
  await assert.rejects(run('edit', plan), { code: 'CONFLICTING_ARGUMENT' });
  assert.equal(called.length, 0);
  await assert.rejects(
    run('edit', {
      version: '0',
      steps: Array(3).fill({ op: 'replace' }),
      after: [{ op: 'verse.overview', path: 'counts.words', expect: 1 }],
    }),
    (error) => error.code === 'STALE_REVISION' && error.details.step === 1 && error.details.applied.length === 1,
  );
  assert.deepEqual(called, ['0', '1']);
});
