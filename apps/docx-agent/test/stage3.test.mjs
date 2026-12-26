import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFile, mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { join } from 'node:path';
import { runFile } from '../src/index.mjs';

const fixture = (name) => fileURLToPath(new URL(`../../docs/public/fixtures/word-compatibility/${name}`, import.meta.url));

test('layout quantifies sections and resolved flow without a template', async () => {
  const response = await runFile(fixture('7-08-per-section-page-setup.docx'), 'read', {
    op: 'verse.layout',
    args: { includeBlocks: true, limit: 20 },
  });
  const layout = response.result;
  assert.equal(layout.sections.length, 3);
  assert.equal(layout.sections[1].columns.count, 2);
  assert.equal(layout.sections[1].geometryStatus, 'valid');
  assert.equal(layout.blocks.total, 11);
  assert.equal(layout.blocks.items[0].evidence, 'sdk-resolved-estimate');
});

test('relations expose reference edges and unresolved counts', async () => {
  const response = await runFile(fixture('9-04-cross-references.docx'), 'read', {
    op: 'verse.relations',
    args: { limit: 100 },
  });
  const graph = response.result;
  assert.equal(graph.counts.bookmarks, 5);
  assert.equal(graph.counts.fields, 8);
  assert.ok(graph.edges.items.some((edge) => edge.type === 'references' && edge.status === 'resolved'));
  assert.equal(graph.counts.unresolved, 0);
  assert.equal(graph.nodes.items.find((node) => node.type === 'bookmark').id.startsWith('bookmark:'), true);
});

test('caller rules generate and execute anchored repair plans', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'verse-stage3-'));
  const source = join(folder, 'source.docx');
  const output = join(folder, 'repaired.docx');
  try {
    await copyFile(fixture('3-08-style-inheritance.docx'), source);
    const version = createHash('sha256').update(await readFile(source)).digest('hex');
    const request = {
      version,
      plan: {
        styleId: 'ChildStyle',
        keys: ['fontSizePt'],
        where: { fontSizePt: 14 },
        inline: { bold: true },
      },
      after: [{
        op: 'verse.ranges',
        args: { styleId: 'ChildStyle', keys: ['bold'], where: { bold: true }, anchors: true, limit: 10 },
        path: 'total',
        expect: 1,
      }],
      output,
    };
    const result = await runFile(source, 'edit', request);
    assert.equal(result.status, 'saved');
    assert.equal(result.plan.generated, 1);
    assert.equal(result.checks.ok, true);
    assert.equal(result.changes.changedRunRangesOrStyles, 1);
  } finally {
    await rm(folder, { recursive: true, force: true, maxRetries: 3 });
  }
});

test('content and tables preserve nested-table coordinates', async () => {
  const source = fixture('6-07-nested-tables.docx');
  const content = (await runFile(source, 'read', {
    op: 'verse.content',
    args: { nonEmpty: true, limit: 100 },
  })).result;
  const tables = (await runFile(source, 'read', {
    op: 'verse.tables',
    args: { includeCells: true, limit: 100 },
  })).result;
  assert.ok(content.items.some((item) => item.tableContext?.tableOrdinal === 1));
  assert.ok(tables.total >= 2);
  assert.ok(tables.items.some((item) => item.parent?.tableOrdinal === 0));
  assert.ok(tables.items.every((item) => item.cellCount > 0));
});

test('acceptance rules return typed evidence without a template', async () => {
  const response = await runFile(fixture('3-08-style-inheritance.docx'), 'read', {
    op: 'verse.acceptance',
    args: {
      rules: [
        { id: 'text', kind: 'requiredText', args: { patterns: ['I am Child Style'] } },
        { id: 'paragraphs', kind: 'counts', args: { field: 'paragraphs', min: 1 } },
        { id: 'geometry', kind: 'layout', args: { requireValidGeometry: true, allowOverflow: true } },
      ],
    },
  });
  assert.equal(response.result.ok, true);
  assert.equal(response.result.passed, 3);
  assert.equal(response.result.failed, 0);
  assert.equal(response.result.unknown, 0);
  assert.ok(response.result.results.every((result) => result.evidence));
});
