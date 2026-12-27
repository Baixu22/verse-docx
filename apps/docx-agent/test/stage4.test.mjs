import test from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { runFile } from '../src/index.mjs';

const fixture = (name) => fileURLToPath(new URL(`../../docs/public/fixtures/word-compatibility/${name}`, import.meta.url));

test('caption inventory preserves compound numbering and image candidates', async () => {
  const response = await runFile(fixture('9-09-captions.docx'), 'read', {
    op: 'verse.captions',
    args: { label: 'Figure', limit: 20 },
  });
  assert.equal(response.result.total, 3);
  assert.deepEqual(response.result.items.map((item) => item.numberText), ['1', '2', '3']);
  assert.ok(response.result.items.every((item) => item.kind === 'figure'));
});

test('caption repair plans target stable caption block addresses', async () => {
  const response = await runFile(fixture('9-09-captions.docx'), 'read', {
    op: 'verse.captionRepairPlan',
    args: { label: 'Figure', text: 'second figure', patch: { text: 'revised figure description' } },
  });
  assert.equal(response.result.matched, 1);
  assert.equal(response.result.generated, 1);
  assert.equal(response.result.steps[0].op, 'replace');
  assert.equal(response.result.steps[0].anchor.blockId, response.result.evidence[0].nodeId);
  assert.equal(response.result.steps[0].anchor.text, response.result.evidence[0].text);
});

test('TOC inventory returns native entries and repair steps', async () => {
  const file = fixture('9-05-table-of-contents.docx');
  const inventory = (await runFile(file, 'read', { op: 'verse.toc', args: { includeEntries: true, limit: 20 } })).result;
  assert.equal(inventory.total, 1);
  assert.ok(inventory.items[0].entryCount > 0);
  assert.ok(inventory.items[0].entries.length > 0);
  const plan = (await runFile(file, 'read', { op: 'verse.tocRepairPlan', args: { mode: 'pageNumbers' } })).result;
  assert.equal(plan.generated, 1);
  assert.equal(plan.steps[0].op, 'toc.update');
  assert.equal(plan.steps[0].args.mode, 'pageNumbers');
});

test('cross-reference inventory exposes target and cached evidence', async () => {
  const response = await runFile(fixture('9-04-cross-references.docx'), 'read', {
    op: 'verse.crossReferences',
    args: { exact: false, limit: 100 },
  });
  assert.ok(response.result.total > 0);
  assert.ok(response.result.items.some((item) => item.target));
  assert.ok(response.result.items.every((item) => item.fieldType === 'REF' || item.fieldType === 'PAGEREF' || item.fieldType === 'NOTEREF'));
});
