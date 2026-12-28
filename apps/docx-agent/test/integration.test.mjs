import assert from 'node:assert/strict';
import { test } from 'node:test';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { SuperDocClient } from '@superdoc/sdk';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { runFile, bindDocument } from '../src/index.mjs';

const fixture = (name) =>
  fileURLToPath(new URL('../../docs/public/fixtures/word-compatibility/' + name + '.docx', import.meta.url));
const dir = async (t) => {
  const path = await mkdtemp(join(tmpdir(), 'verse-test-'));
  t.after(() => rm(path, { recursive: true, force: true, maxRetries: 3 }));
  return path;
};
const handle = async (t, file) => {
  const stateDir = await mkdtemp(join(tmpdir(), 'verse-sdk-'));
  const client = new SuperDocClient({ stateDir, startupTimeoutMs: 30000 });
  t.after(async () => {
    await client.dispose();
    await rm(stateDir, { recursive: true, force: true, maxRetries: 3 });
  });
  await client.connect();
  const doc = await client.open({ doc: fixture(file) });
  return { client, doc, run: await bindDocument(client, doc) };
};

test('catalog follows current document capabilities, distinguishes modes and hides session controls', async (t) => {
  const { doc, run } = await handle(t, '1-01-bold-italic');
  const caps = await doc.capabilities.get({});
  const { result } = await run('catalog');
  const writes = ['tables.setCellContent', 'tables.applyThreeLine', 'blocks.deleteSection', 'blocks.copySection'];
  for (const name of writes) assert.ok(result.operations.write.includes(name), name);
  assert.ok(result.operations.read.includes('sections.splitDocument'));
  const native = Object.values(caps.operations).filter((o) => o.available).length;
  const { result: extensions } = await run('catalog', { search: 'verse.', mode: 'write' });
  assert.equal(result.groups.verse.write, extensions.total);
  assert.equal(result.total - result.groups.verse.read - result.groups.verse.write, native + writes.length + 1);
  const {
    result: { items },
  } = await run('catalog', { search: 'tables.setCellText', mode: 'write' });
  assert.equal(items[0].op, 'tables.setCellText');
  const spec = (await run('catalog', { op: 'format.apply', param: 'inline' })).result;
  assert.ok(spec.parameter.schema.properties.fontSize);
  const full = (await run('catalog', { op: 'format.apply' })).result.parameters;
  assert.equal(full.type, 'object');
  assert.deepEqual(full.properties.inline.properties, spec.parameter.schema.properties);
  assert.doesNotMatch(JSON.stringify(full), /"type":"json"/u);
  const spacing = (await run('catalog', { op: 'format.paragraph.setSpacing' })).result.parameters;
  assert.deepEqual(spacing.properties.lineRule.oneOf.map((item) => item.const), ['auto', 'exact', 'atLeast']);
  const table = (await run('catalog', { op: 'verse.table' })).result;
  assert.ok(table.required.includes('nodeId'));
  for (const name of ['executeCode', 'save', 'close', '__proto__', 'constructor', 'client.dispose']) {
    await assert.rejects(run('read', { op: name }), { code: 'UNKNOWN_OPERATION' });
  }
  await assert.rejects(run('read', { op: 'replace' }), { code: 'WRONG_MODE' });
  await assert.rejects(run('read', { op: 'blocks.list', args: { sessionId: 'wrong' } }), { code: 'UNKNOWN_PARAMETER' });
  await assert.rejects(
    run('edit', {
      version: '0',
      steps: [{ op: 'insert', args: { valueFile: 'file' } }],
      after: [{ op: 'info', path: 'counts.words', expect: 5 }],
    }),
    { code: 'UNKNOWN_PARAMETER' },
  );
});

test('find limits context, resolves a repeated match and returns direct and effective formatting', async (t) => {
  const { run } = await handle(t, '1-01-bold-italic');
  const read = async (op, args) => (await run('read', { op, args })).result;
  const { items, total, next } = await read('verse.find', { text: 'bold', context: 2, limit: 1 });
  assert.ok(total >= 2);
  assert.equal(next, 1);
  assert.equal(items.length, 1);
  assert.ok(items[0].context.left.length <= 2);
  assert.equal(JSON.stringify(items).includes('v2-text:'), false);
  await assert.rejects(read('verse.format', { text: 'bold' }), { code: 'AMBIGUOUS_TARGET' });
  const data = await read('verse.format', { ...items[0].anchor, keys: ['bold', 'italic'] });
  assert.equal(data.effective.bold.value, true);
  assert.equal(data.direct.bold.value, true);
  const projected = await run('read', {
    op: 'blocks.list',
    args: { limit: 2 },
    path: 'blocks',
    pick: ['nodeId', 'nodeType'],
  });
  assert.deepEqual(Object.keys(projected.result[0]), ['nodeId', 'nodeType']);
});

test('resolve inherited properties separately from character formatting', async (t) => {
  const { run } = await handle(t, '3-08-style-inheritance');
  const { result: style } = await run('read', { op: 'verse.style', args: { id: 'ChildStyle' } });
  assert.equal(style.resolvedRun.fontSize, 14);
  assert.equal(style.runProvenance.fonts.sourceRef, 'BaseStyle');
  assert.equal(style.runProvenance.fontSize.sourceRef, 'ChildStyle');
  assert.equal(style.resolvedRun.fonts.eastAsia, 'Arial');
  const {
    result: {
      items: [{ anchor }],
    },
  } = await run('read', { op: 'verse.find', args: { text: 'I am Child Style' } });
  const { result: paragraph } = await run('read', { op: 'verse.paragraph', args: { blockId: anchor.blockId } });
  assert.equal(paragraph.styleId, 'ChildStyle');
  assert.equal(paragraph.resolved.indent.firstLine, 36);
  const crossCheck = {
    op: 'verse.format',
    args: { ...anchor, keys: ['fontSize'] },
    path: 'effective.fontSize.value',
    expectFrom: { op: 'verse.style', args: { id: paragraph.styleId }, path: 'resolvedRun.fontSize' },
  };
  const cross = await run('audit', {
    checks: [
      crossCheck,
      { ...crossCheck, expectFrom: { ...crossCheck.expectFrom, path: 'resolvedRun.bold' } },
      { ...crossCheck, expectFrom: { ...crossCheck.expectFrom, path: 'missing' } },
    ],
  });
  assert.equal(cross.result.passed, 1);
  assert.equal(cross.result.failed, 1);
  assert.equal(cross.result.unknown, 1);
  await assert.rejects(run('read', { op: 'verse.style', args: { id: 'absent' } }), { code: 'STYLE_MISSING' });
});

test('retain field cache when discovery text is empty', async (t) => {
  const { run } = await handle(t, '9-04-cross-references');
  const { result } = await run('read', { op: 'verse.references' });
  assert.equal(result.total, 7);
  const ref = result.items.find((f) => f.fieldType === 'PAGEREF');
  assert.equal(ref.cached, '2');
  assert.equal(ref.listed, true);
  assert.equal(ref.resolvedText, '');
});

test('table coordinates survive merged cells and paging', async (t) => {
  const { run } = await handle(t, '6-03-merge-split-cells');
  const tables = await run('read', { op: 'blocks.list', args: { nodeTypes: ['table'] }, path: 'blocks.*.nodeId' });
  const query = (index, args) => run('read', { op: 'verse.table', args: { nodeId: tables.result[index], ...args } });
  const { result: r } = await query(0, { limit: 1 });
  assert.equal(r.items[0].colspan, 4);
  assert.equal(r.next, 1);
  assert.equal((await query(0, { row: 1, column: 3 })).result.items[0].text, 'D2');
  assert.equal((await query(1, { row: 0, column: 0 })).result.items[0].rowspan, 3);
});

test('nested table paragraph projections stay with their containing cell', async (t) => {
  const { run } = await handle(t, '6-07-nested-tables');
  const { result: ids } = await run('read', {
    op: 'blocks.list',
    args: { nodeTypes: ['table'] },
    path: 'blocks.*.nodeId',
  });
  for (const [nodeId, text] of [
    [ids[1], 'Level 3'],
    [ids[2], '100% wide'],
  ]) {
    const {
      result: [cell],
    } = await run('read', { op: 'verse.table', args: { nodeId, row: 0, column: 1 }, path: 'items' });
    assert.ok(cell.text.includes(text));
    assert.ok(cell.blockIds.includes(cell.blockId));
    assert.notEqual(cell.blockIds[0], cell.blockId);
  }
});

test('the CLI previews the shipped authoring plan and returns reopened observations', async () => {
  const cli = fileURLToPath(new URL('../cli.mjs', import.meta.url));
  const plan = fileURLToPath(new URL('../examples/new.json', import.meta.url));
  const { stdout } = await promisify(execFile)(process.execPath, [cli, 'edit', '--new', '@' + plan]);
  const receipt = JSON.parse(stdout);
  assert.equal(receipt.status, 'preview');
  assert.equal(receipt.checks.passed, 3);
  assert.deepEqual(receipt.checks.results.find((r) => r.id === 'quantity').actual, ['数量', '18']);
});

test('profile rechecks unprojectable text through the exact SDK selection', async (t) => {
  const { run } = await handle(t, '1-30-special-symbols');
  const { result } = await run('read', { op: 'verse.profile' });
  assert.equal(result.queryUnresolvedPages, 1);
  assert.ok(result.recoveredSelections > 0);
  assert.ok(result.items.some((row) => row.selectionCount > 0 && row.values.fontSizePt === 12));
});

test('mixed fields yield exact formatting ranges and reusable text anchors on demand', async (t) => {
  const { run } = await handle(t, '10-01-stored-fields');
  const { result: p } = await run('read', { op: 'verse.profile' });
  assert.equal(p.missing, 0);
  assert.equal(p.splitSelections, 2);
  const { result: found } = await run('read', { op: 'verse.find', args: { text: 'I am a result with' } });
  const blockId = found.items[0].anchor.blockId;
  const query = { blockId, keys: ['bold', 'italic'] };
  const { result: all } = await run('read', { op: 'verse.ranges', args: query });
  assert.equal(all.total, 5);
  assert.ok(all.items.every((r) => !r.anchor));
  const { result: hit } = await run('read', {
    op: 'verse.ranges',
    args: { ...query, where: { bold: true }, anchors: true },
  });
  assert.equal(hit.total, 1);
  const [row] = hit.items;
  assert.equal(row.source, 'selection');
  assert.deepEqual(row.range, { start: 19, end: 23 });
  assert.equal(row.anchor.text, 'bold');
  const { result: checked } = await run('read', { op: 'verse.format', args: { ...row.anchor, keys: ['bold'] } });
  assert.equal(checked.effective.bold.value, true);
});

test('profile walks past one hundred results and keeps coverage information', async (t) => {
  const { run } = await handle(t, '6-05-repeated-header-rows');
  const { result: r } = await run('read', { op: 'verse.profile', args: { limit: 1 } });
  assert.ok(r.runs >= 124);
  assert.equal(r.missing, 0);
  assert.ok(r.items[0].example.blockId);
  const {
    result: [nodeId],
  } = await run('read', { op: 'blocks.list', args: { nodeTypes: ['table'] }, path: 'blocks.*.nodeId' });
  const all = await run('audit', {
    details: true,
    checks: [{ op: 'verse.table', args: { nodeId }, path: 'items.*.rowspan', compare: 'every', expect: 1 }],
  });
  assert.ok(all.result.results[0].observed > 100);
  assert.equal(all.result.ok, true);
});

test('compose table creation, exact edits and checks using returned IDs, with immutable input and exclusive output', async (t) => {
  const folder = await dir(t);
  const source = join(folder, '表格.docx'),
    output = join(folder, '修订.docx');
  const bind = { nodeId: '0.table.nodeId' };
  const seed = {
    version: 'new',
    output: source,
    steps: [
      { op: 'create.table', args: { rows: 2, columns: 2 } },
      { op: 'tables.setCellText', bind, args: { rowIndex: 0, columnIndex: 0, text: '指标' } },
      { op: 'tables.setCellText', bind, args: { rowIndex: 1, columnIndex: 0, text: '18' } },
      { op: 'create.paragraph', args: { text: '中文测量值 95.0% 。' } },
    ],
    after: [{ op: 'verse.table', bind, args: { column: 0 }, path: 'items.*.text', expect: ['指标', '18'] }],
  };
  const { version } = await runFile(null, 'edit', seed);
  const bytes = await readFile(source);
  const [nodeId] = (
    await runFile(source, 'read', { op: 'blocks.list', args: { nodeTypes: ['table'] }, path: 'blocks.*.nodeId' })
  ).result;
  const cell = { op: 'verse.table', args: { nodeId, row: 1, column: 0 }, path: 'items.0.text' };
  const anchor = { text: '95.0%' };
  const plan = {
    version,
    output,
    before: [{ ...cell, expect: '18' }],
    steps: [
      { op: 'format.apply', anchor, args: { inline: { bold: true, fontSize: 15 } } },
      { op: 'replace', anchor, args: { text: '90.0%' } },
      { op: 'tables.setCellText', args: { nodeId, rowIndex: 1, columnIndex: 0, text: '19' } },
      { op: 'create.paragraph', args: { text: '另起一段。' } },
    ],
    after: [
      { op: 'verse.format', args: { text: '90.0%', keys: ['fontSize'] }, path: 'effective.fontSize.value', expect: 15 },
      { ...cell, expect: '19' },
      { op: 'verse.find', args: { text: '另起一段。' }, path: 'total', expect: 1 },
      { op: 'verse.find', args: anchor, path: 'total', expect: 0 },
    ],
  };
  const result = await runFile(source, 'edit', plan);
  assert.equal(result.checks.passed, 4);
  assert.equal(result.saveDifferences.changedBlocks, 0);
  assert.notEqual(version, result.version);
  assert.deepEqual(await readFile(source), bytes);
  await assert.rejects(runFile(source, 'edit', { ...plan, output: source }), { code: 'EEXIST' });
  assert.deepEqual(await readFile(source), bytes);
  const check = await runFile(output, 'audit', { checks: plan.after });
  assert.equal(check.version, result.version);
  assert.equal(check.result.ok, true);
  assert.equal(check.result.results.length, 0);
  assert.deepEqual((await readdir(folder)).sort(), ['修订.docx', '表格.docx'].sort());
});

test('stale input, mismatches, ambiguous selections and missing evidence never publish an output', async (t) => {
  const folder = await dir(t);
  const output = join(folder, 'candidate.docx');
  const file = fixture('1-01-bold-italic');
  const { version } = await runFile(file, 'read', { op: 'verse.overview' });
  const plan = {
    version,
    output,
    steps: [{ op: 'create.paragraph', args: { text: 'example' } }],
    after: [{ op: 'verse.find', args: { text: 'missing' }, path: 'total', expect: 1 }],
  };
  for (const [code, change] of [
    ['STALE_SOURCE', { version: 'stale' }],
    ['PRECONDITION_FAILED', { before: plan.after }],
    ['POSTCONDITION_FAILED', {}],
    ['POSTCONDITION_FAILED', { after: [{ op: 'info', path: 'missing', expect: 1 }] }],
    ['AMBIGUOUS_TARGET', { steps: [{ op: 'replace', anchor: { text: 'example' }, args: { text: 'other' } }] }],
  ]) {
    await assert.rejects(runFile(file, 'edit', { ...plan, ...change }), { code });
    assert.deepEqual(await readdir(folder), []);
  }
});

test('preview detects just a formatting change, and reopens comments and tracked revisions', async () => {
  const file = fixture('1-01-bold-italic');
  const { version } = await runFile(file, 'read', { op: 'verse.overview' });
  const anchor = { text: 'Bold and italic' };
  const fmt = await runFile(file, 'edit', {
    version,
    steps: [{ op: 'format.apply', anchor, args: { inline: { fontSize: 14 } } }],
    after: [{ op: 'verse.format', args: { ...anchor, keys: ['fontSize'] }, path: 'direct.fontSize.value', expect: 14 }],
  });
  assert.equal(fmt.changes.changedBlocks, 0);
  assert.equal(fmt.changes.changedRunRangesOrStyles, 1);
  assert.equal(fmt.saveDifferences.changedRunRangesOrStyles, 0);
  for (const [step, op] of [
    [{ op: 'comments.create', anchor, args: { text: 'Review this' } }, 'comments.list'],
    [{ op: 'replace', anchor, args: { text: 'Revised title', changeMode: 'tracked' } }, 'trackChanges.list'],
  ]) {
    const result = await runFile(file, 'edit', {
      version,
      steps: [step],
      after: [{ op, path: 'total', compare: 'gte', expect: 1 }],
    });
    assert.equal(result.status, 'preview');
    assert.equal(result.checks.ok, true);
  }
});
