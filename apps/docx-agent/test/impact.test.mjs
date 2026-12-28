import assert from 'node:assert/strict';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { bindDocument, runFile } from '../src/index.mjs';

const fixture = (name) => fileURLToPath(new URL('../../docs/public/fixtures/word-compatibility/' + name + '.docx', import.meta.url));
const asList = (rows) => ({ list: async ({ offset = 0, limit = 100 }) => {
  const items = rows.slice(offset, offset + limit);
  return { items, total: rows.length, page: { offset, returned: items.length } };
} });
const item = (nodeId, listId, kind = 'ordered') => ({
  address: { kind: 'block', nodeType: 'listItem', nodeId }, listId, marker: kind === 'ordered' ? '1.' : '•',
  path: [1], level: 0, kind, ordinal: 1, text: nodeId,
});
const request = { op: 'verse.listRepairPlan', args: { text: 'selected', patch: { kind: 'bullet' } } };
const after = [{ op: 'verse.lists', args: { text: 'selected' }, path: 'items.0.kind', expect: 'bullet' }];
async function setup({ adjacent = false, effect = () => {} } = {}) {
  const rows = [item('selected', 'A'), item('second', 'A'), item('neighbor', 'B', 'bullet')];
  const blocks = rows.map((row) => row.address);
  if (!adjacent) blocks.splice(2, 0, { nodeId: 'gap', nodeType: 'paragraph' });
  let writes = 0;
  const doc = {
    info: async () => ({ revision: String(writes) }),
    capabilities: { get: async () => ({ operations: { 'lists.setType': { available: true } } }) },
    query: { match: async () => ({}) },
    blocks: { list: async () => ({ blocks, total: blocks.length }) },
    lists: { ...asList(rows), setType: async () => {
      writes++;
      for (const row of rows.slice(0, 2)) Object.assign(row, { kind: 'bullet', marker: '•' });
      effect(rows);
      return { success: true };
    } },
  };
  const client = {
    describe: async () => ({ operations: [{ id: 'doc.lists.setType', mutates: true }] }),
    describeCommand: async () => ({ operation: { id: 'doc.lists.setType', params: [{ name: 'target' }, { name: 'kind' }] } }),
  };
  const run = await bindDocument(client, doc);
  const { result: { steps, impact } } = await run('read', request);
  return { run, steps, impact, writes: () => writes, rows };
}

test('list confirmation binds the reviewed operation, its members and adjacent merge candidates', async () => {
  const { run, steps, impact, writes, rows } = await setup({ adjacent: true, effect: (items) => { items[2].listId = 'A'; } });
  assert.equal(impact.lists.affected, 3);
  assert.deepEqual(impact.lists.possibleMerges, ['B']);
  const edit = { version: '0', steps, after };
  await assert.rejects(run('edit', edit), (e) => e.code === 'IMPACT_CONFIRMATION_REQUIRED' && e.details.applied.length === 0);
  const confirmImpact = impact.confirmation;
  const changed = [{ ...steps[0], args: { ...steps[0].args, kind: 'ordered' } }];
  await assert.rejects(run('edit', { ...edit, steps: changed, confirmImpact }), { code: 'IMPACT_CHANGED' });
  rows[1].text = 'other';
  await assert.rejects(run('edit', { ...edit, confirmImpact }), { code: 'IMPACT_CHANGED' });
  assert.equal(writes(), 0);
  rows[1].text = 'second';
  const result = await run('edit', { ...edit, confirmImpact });
  assert.equal(result.impact.lists.changed, 3);
});

test('neighbor marker, unauthorized merge, text, and unselected levels remain protected under a weak after check', async () => {
  for (const effect of [
    (rows) => { rows[2].marker = '?'; }, (rows) => { rows[2].listId = 'A'; },
    (rows) => { rows[1].level = 2; }, (rows) => { rows[0].text = 'selected corrupt'; },
    (rows) => { rows.reverse(); },
  ]) {
    const { run, steps, impact } = await setup({ effect });
    assert.equal(impact.lists.protected, 1);
    await assert.rejects(run('edit', { version: '0', steps, after, confirmImpact: impact.confirmation }),
      (e) => e.code === 'IMPACT_EXCEEDED' && e.details.applied.length === 1 && e.details.domain === 'lists');
  }
});

test('a later list page participates in the scope, matching and protection sets', async () => {
  const items = Array.from({ length: 110 }, (_, i) => item(String(i), i < 105 ? 'A' : 'B'));
  const doc = { capabilities: { get: async () => ({ operations: {} }) }, info: async () => ({ revision: '0' }),
    lists: asList(items), blocks: { list: async ({ offset, limit }) => ({ total: items.length,
      blocks: items.slice(offset, offset + limit).map((row) => row.address) }) } };
  const run = await bindDocument({ describe: async () => ({ operations: [] }) }, doc);
  const { result } = await run('read', { ...request, args: { where: { nodeId: '104' }, patch: { level: 1 } } });
  assert.equal(result.matched, 1);
  assert.equal(result.impact.lists.affected, 105);
  assert.equal(result.impact.lists.protected, 5);
});

test('one matching item exposes the entire 12-item sequence; the saved list diff leaves six neighbors intact', async () => {
  const file = fixture('5-06-multilevel-lists');
  const { result, version } = await runFile(file, 'read', { ...request, args: {
    text: 'Level 2 again', patch: { level: 0, kind: 'bullet' },
  } });
  const { steps, impact } = result;
  assert.equal(result.matched, 1);
  assert.equal(impact.lists.affected, 12);
  assert.equal(impact.lists.protected, 6);
  assert.equal(impact.lists.selected, 1);
  const resultFile = await runFile(file, 'edit', { version, steps, confirmImpact: impact.confirmation,
    after: [{ op: 'verse.lists', args: { text: 'Level 2 again' }, path: 'items.0.kind', expect: 'bullet' }] });
  assert.equal(resultFile.changes.changedListItems, 12);
  assert.equal(resultFile.saveDifferences.changedListItems, 0);
  assert.equal(resultFile.impact.lists.changed, 12);
});

test('paragraph page flow is visible even with no change to text', async () => {
  const file = fixture('1-01-bold-italic');
  const { result, version } = await runFile(file, 'read', { op: 'verse.paragraphRepairPlan',
    args: { text: 'Bold and italic', patch: { flow: { pageBreakBefore: true } } } });
  const response = await runFile(file, 'edit', { version, details: true, steps: result.steps, after: [
    { op: 'verse.find', args: { text: 'Bold and italic' }, path: 'total', expect: 1 },
  ] });
  assert.equal(response.changes.changedParagraphFlow, 1);
  assert.deepEqual(response.changes.flowExamples, [result.steps[0].args.target.nodeId]);
});

test('raw style definition writes expose inherited consumers and broader document scope', async () => {
  const file = fixture('3-08-style-inheritance');
  // styles.apply accepts half-points; the SDK's resolved style view reports points.
  const steps = [{ op: 'styles.apply', args: { target: { scope: 'style', styleId: 'BaseStyle', channel: 'run' }, patch: { fontSize: 38 } } }];
  const { result, version } = await runFile(file, 'read', { op: 'verse.editImpact', args: { steps } });
  assert.equal(result.styles.scope, 'document');
  assert.ok(result.styles.references > 0);
  assert.ok(result.styles.styleIds.includes('ChildStyle'));
  const plan = { version, steps, after: [
    { op: 'verse.style', args: { id: 'BaseStyle' }, path: 'resolvedRun.fontSize', expect: 19 },
    { op: 'verse.style', args: { id: 'ChildStyle' }, path: 'resolvedRun.fontSize', expect: 14 },
  ] };
  await assert.rejects(runFile(file, 'edit', plan), { code: 'IMPACT_CONFIRMATION_REQUIRED' });
  const preview = await runFile(file, 'edit', { ...plan, confirmImpact: result.confirmation });
  assert.equal(preview.impact.styles.definitionsChanged, true);
});

test('section impact exposes the paragraph range and verifies untouched geometry on reopen', async () => {
  const file = fixture('7-08-per-section-page-setup');
  const { version, result } = await runFile(file, 'read', { op: 'verse.sectionRepairPlan',
    args: { sectionIndex: 1, patch: { margins: { left: 1.25 } } } });
  assert.equal(result.impact.sections.protected, 2);
  assert.deepEqual(result.impact.sections.ranges[0].range, { startParagraphIndex: 4, endParagraphIndex: 7 });
  const response = await runFile(file, 'edit', { version, steps: result.steps, confirmImpact: result.impact.confirmation,
    after: [{ op: 'verse.sections', args: { sectionIndex: 1 }, path: 'items.0.margins.left', expect: 1.25 }] });
  assert.equal(response.changes.changedSections, 1);
});

test('setValue can split the selected sequence without exposing the following one', async () => {
  const file = fixture('5-06-multilevel-lists');
  const { version, result } = await runFile(file, 'read', { ...request, args: {
    text: 'Level 1 again', patch: { value: 7 },
  } });
  assert.deepEqual(result.impact.lists.possibleSplits, [result.steps[0].args.target.nodeId]);
  const response = await runFile(file, 'edit', { version, steps: result.steps, confirmImpact: result.impact.confirmation,
    after: [{ op: 'verse.lists', args: { text: 'Level 1 again' }, path: 'items.0.ordinal', expect: 7 }] });
  assert.equal(response.impact.lists.protected, 6);
});

test('a section write must not alter a sibling or an unrequested property of the same section', async () => {
  const { confirmImpact, editImpact } = await import('../src/impact.mjs');
  const rows = [0, 1].map((index) => ({ address: { sectionId: 'section-' + index }, index,
    range: { startParagraphIndex: index, endParagraphIndex: index }, margins: { left: 1, right: 1 } }));
  const steps = [{ op: 'sections.setPageMargins', args: { target: rows[0].address, left: 2 } }];
  const doc = { sections: asList(rows) };
  const { confirmation } = await editImpact(doc, { steps });
  const verify = await confirmImpact(doc, steps, confirmation);
  for (const index of [0, 1]) {
    const changed = structuredClone(rows);
    changed[0].margins.left = 2;
    changed[index].margins.right = 2;
    await assert.rejects(verify({ sections: asList(changed) }), { code: 'IMPACT_EXCEEDED' });
  }
});
