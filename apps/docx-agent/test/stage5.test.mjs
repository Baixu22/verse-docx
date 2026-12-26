import test from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { runFile } from '../src/index.mjs';

const fixture = (name) => fileURLToPath(new URL(`../../docs/public/fixtures/word-compatibility/${name}`, import.meta.url));

test('list inventory preserves multi-level sequence and marker evidence', async () => {
  const response = await runFile(fixture('5-06-multilevel-lists.docx'), 'read', {
    op: 'verse.lists',
    args: { includeState: true, limit: 100 },
  });
  assert.equal(response.result.total, 18);
  assert.equal(response.result.items[0].level, 0);
  assert.deepEqual(response.result.items[1].path, [1, 1]);
  assert.equal(response.result.items[1].marker, 'a.');
  assert.ok(response.result.items[0].state);
  assert.equal(response.result.sequences.length, 2);
});

test('list repair plans generate native level and type operations', async () => {
  const response = await runFile(fixture('5-06-multilevel-lists.docx'), 'read', {
    op: 'verse.listRepairPlan',
    args: {
      text: 'Level 2 again',
      patch: { level: 0, kind: 'bullet' },
    },
  });
  assert.equal(response.result.matched, 1);
  assert.equal(response.result.generated, 2);
  assert.deepEqual(response.result.steps.map((step) => step.op), ['lists.setLevel', 'lists.setType']);
  assert.equal(response.result.steps[0].args.target.nodeType, 'listItem');
});

test('section inventory quantifies geometry and header/footer references', async () => {
  const response = await runFile(fixture('7-08-per-section-page-setup.docx'), 'read', {
    op: 'verse.sections',
    args: { limit: 20 },
  });
  assert.equal(response.result.total, 3);
  assert.ok(response.result.items.every((section) => section.geometry.valid));
  assert.equal(response.result.items[1].columns.count, 2);
  assert.equal(response.result.items[0].address.kind, 'section');
});

test('section repair plans generate margin and column operations', async () => {
  const response = await runFile(fixture('7-08-per-section-page-setup.docx'), 'read', {
    op: 'verse.sectionRepairPlan',
    args: {
      sectionIndex: 1,
      patch: { margins: { left: 1.25, right: 1.25 }, columns: { count: 1, gap: 0.5, equalWidth: true } },
    },
  });
  assert.equal(response.result.matched, 1);
  assert.deepEqual(response.result.steps.map((step) => step.op), ['sections.setPageMargins', 'sections.setColumns']);
  assert.equal(response.result.steps[0].args.target.kind, 'section');
});

test('acceptance rules validate list structure and section geometry', async () => {
  const response = await runFile(fixture('5-06-multilevel-lists.docx'), 'read', {
    op: 'verse.acceptance',
    args: {
      rules: [
        { id: 'list', kind: 'listIntegrity', args: { minItems: 18, requireContiguousLevels: true, items: [{ text: 'Level 1', level: 0 }] } },
        { id: 'sections', kind: 'sectionGeometry', args: { minSections: 1, requireValidGeometry: true } },
      ],
    },
  });
  assert.equal(response.result.ok, true);
  assert.equal(response.result.passed, 2);
  assert.equal(response.result.failed, 0);
  assert.equal(response.result.unknown, 0);
});
