import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { bindDocument, problem } from '../src/index.mjs';
import { views } from '../src/contracts.mjs';
import { encode } from '../src/transport.mjs';

const op = 'verse.acceptance';
const schema = views[op][1];
const rule = (kind, args, id = kind) => ({ id, kind, args });

async function fixture(overrides = {}) {
  const client = {
    describe: async () => ({ operations: [{ id: 'doc.replace', mutates: true }] }),
    describeCommand: async () => ({ operation: { id: 'doc.replace', params: [] } }),
  };
  const doc = {
    capabilities: { get: async () => ({ operations: { replace: { available: true } } }) },
    info: async () => ({ revision: '0', counts: { paragraphs: 12 } }),
    extract: async () => ({ blocks: [] }),
    ...overrides,
  };
  const run = await bindDocument(client, doc);
  const check = async (...rules) => (await run('read', { op, args: { rules } })).result;
  return { run, check };
}

function cell(tableOrdinal, columnIndex, text, rowIndex = 0) {
  return {
    nodeId: [tableOrdinal, rowIndex, columnIndex].join(':'), type: 'paragraph', text,
    tableContext: { tableOrdinal, rowIndex, columnIndex },
  };
}

test('all rule contracts are discoverable within the transport budget and accept the shipped profiles', async () => {
  const { run } = await fixture();
  const summary = await run('catalog', { op, param: 'rules' });
  assert.ok(!JSON.parse(encode(summary)).truncated);
  const kinds = summary.result.parameters.items.properties.kind.enum;
  assert.ok(kinds.length >= 21 && kinds.includes('abstract'));
  for (const kind of kinds) {
    const detail = await run('catalog', { op, param: 'rules.' + kind });
    assert.ok(!JSON.parse(encode(detail)).truncated, kind);
    assert.equal(detail.result.parameters.additionalProperties, false, kind);
    assert.ok(Object.keys(detail.result.parameters.properties).length > 0, kind);
    assert.equal(schema.safeParse({ rules: [rule(kind, { typo: true })] }).success, false, kind);
  }
  await assert.rejects(run('catalog', { op, param: 'rules.constructor' }), { code: 'UNKNOWN_PARAMETER' });
  for (const suffix of ['', '.fine', '.exact']) {
    const url = new URL('../../../examples/thesis/opening-report' + suffix + '.acceptance.json', import.meta.url);
    const profile = schema.parse(JSON.parse(await readFile(url, 'utf8')));
    for (const { kind, args } of profile.rules) {
      assert.equal(schema.safeParse({ rules: [rule(kind, { ...args, typo: 1 })] }).success, false, kind);
      if (kind === 'paragraphFormat') assert.equal(args.items[0].properties['direct.alignment'], 'center');
    }
  }
});

test('invalid criteria are rejected, not silently dropped or treated as document evidence', async () => {
  const { check } = await fixture();
  for (const invalid of [
    rule('counts', { field: 'paragraphs', minimum: 99999 }),
    rule('counts', { field: 'paragraphCount', min: 1 }),
    rule('counts', { field: 'paragraphs' }),
    rule('counts', { field: 'paragraphs', min: 4, max: 3 }),
    rule('counts', { field: 'paragraphs', min: 4, expect: 1 }),
    rule('counts', { field: 'paragraphs', min: '1' }),
    rule('requiredText', { patterns: [{ text: '(', regex: true }] }),
    rule('requiredText', { patterns: ['A'], items: ['B'] }),
    rule('dateOrder', { column: 1 }),
    rule('tableLabels', { tableOrdinal: 0, labels: [{ label: 'student', tableOrdinal: 1 }] }),
    rule('tableStructure', { items: [{ tableOrdinal: 0, cells: [{ row: 0, column: 1, value: 'A' }] }] }),
    rule('pagination', { pageOf: [{ page: 2 }] }),
    rule('numbering', { start: 4, end: 3, contiguous: true }),
    rule('sectionGeometry', { margins: [{ sectionIndex: 0, leftCm: 5 }] }),
    rule('listIntegrity', { items: [{ text: 'A', level: 9 }] }),
  ]) {
    await assert.rejects(check(invalid), (e) => problem(e).code === 'INVALID_REQUEST', JSON.stringify(invalid));
  }
  const valid = rule('counts', { field: 'paragraphs', min: 99 });
  assert.equal((await check(valid)).failed, 1);
  assert.equal((await check(rule('counts', { field: 'pages', min: 1 }))).unknown, 1);
  assert.deepEqual(schema.parse({ rules: [rule('layout')] }).rules[0].args, {});
  await assert.rejects(check(valid, valid), /duplicate/i);
});

test('bad postconditions cannot reach the first write on a live handle, even with receipt bindings', async () => {
  let writes = 0;
  const { run } = await fixture({ replace: async () => { writes++; return {}; } });
  for (const bind of [undefined, {}, { includeEvidence: '0.flag' }]) {
    const args = { rules: [rule('counts', { field: 'paragraphs', mininum: 99999 })] };
    await assert.rejects(run('edit', {
      version: '0', steps: [{ op: 'replace' }], after: [{ op, args, bind, path: 'ok', expect: true }],
    }), /mininum/);
    assert.equal(writes, 0);
  }
});

test('the rule-level table selector applies to both shorthand labels and detailed conditions', async () => {
  const blocks = [cell(0, 0, '学生姓名'), cell(0, 1, ''), cell(1, 0, '学生姓名'), cell(1, 1, '张三')];
  const { check } = await fixture({ extract: async () => ({ blocks }) });
  const result = await check(
    rule('tableLabels', { tableOrdinal: 0, labels: ['学生姓名'] }, 'cover'),
    rule('tableLabels', { tableOrdinal: 0, items: [{ label: '学生姓名', value: '张三' }] }, 'cover2'),
    rule('tableLabels', { labels: [{ label: '学生姓名', tableOrdinal: 1, value: '张三' }] }, 'target'),
  );
  assert.deepEqual(result.results.map((r) => r.status), ['failed', 'failed', 'passed']);
  assert.equal(result.results[0].evidence.checks[0].matches.length, 1);
});

test('format assertions inspect every selected paragraph, unlike pre-filters', async () => {
  const blocks = ['1', '2'].map((nodeId) => ({ nodeId, type: 'paragraph', text: '摘要' }));
  const body = blocks.map(({ nodeId }) => ({
    paragraphIds: { paraId: nodeId }, paragraph: { props: { alignment: nodeId === '1' ? 'center' : 'left' } },
  }));
  const { check } = await fixture({ extract: async () => ({ blocks }), get: async () => ({ body }) });
  const properties = { 'direct.alignment': 'center' };
  const { results } = await check(
    rule('paragraphFormat', { items: [{ text: '摘要', properties }] }, 'assert'),
    rule('paragraphFormat', { items: [{ text: '摘要', where: properties, min: 1, max: 1 }] }, 'filter'),
  );
  assert.deepEqual(results.map((r) => r.status), ['failed', 'passed']);
  assert.equal(results[0].evidence.checks[0].mismatches[0].nodeId, '2');
});

function inventory(items, extra = () => ({})) {
  return { list: async ({ offset, limit }) => {
    const slice = items.slice(offset, offset + limit);
    return { items: slice, total: items.length, page: { offset, returned: slice.length }, ...extra(slice, offset) };
  } };
}

test('table and paragraph decisions precede paging and preview clipping, sharing one extraction', async () => {
  const long = 'x'.repeat(4050) + '越界标记';
  const blocks = Array.from({ length: 101 }, (_, i) => cell(i, 0, i === 100 ? '' : i === 0 ? long : 'ok'));
  const body = blocks.map(({ nodeId }) => ({ paragraphIds: { paraId: nodeId }, paragraph: {} }));
  let extracts = 0, models = 0;
  const { run, check } = await fixture({
    extract: async () => { extracts++; return { blocks }; }, get: async () => { models++; return { body }; },
  });
  const result = await check(
    rule('emptyCells', {}, 'all'), rule('emptyCells', { tableOrdinal: 100 }, 'last'),
    rule('emptyCells', { tableOrdinal: 500 }, 'absent'),
    rule('tableStructure', { items: [100, { tableOrdinal: 0, cells: [{ row: 0, column: 0, text: long }] }] }),
    rule('paragraphFormat', { items: [{ text: '越界标记', min: 1 }] }),
  );
  assert.deepEqual(result.results.map((r) => r.status), ['failed', 'failed', 'failed', 'passed', 'passed']);
  assert.equal(result.results[0].evidence.tablesScanned, 101);
  assert.equal(result.results[0].evidence.examples[0].tableOrdinal, 100);
  assert.equal(result.results[2].evidence.tablesScanned, 0);
  assert.deepEqual([extracts, models], [1, 1]);
  const preview = (await run('read', { op: 'verse.paragraphs', args: { text: '越界标记', maxText: 120 } })).result;
  assert.equal(preview.total, 1);
  assert.equal(preview.items[0].text.length, 120);
  assert.equal(preview.items[0].textTruncated, true);
  assert.equal((await run('read', { op: 'verse.tables', args: { limit: 10 } })).result.next, 10);
});

const field = (i, target) => ({
  fieldNodeId: 'f' + i, instructionText: ' REF ' + target, resultText: '1', complete: true,
});
const stories = (fields) => ({ stories: [{ storyId: 'main', fields }] });

test('field inventory accepts full SDK stories or paged stories, including the last broken REF', async () => {
  const fields = Array.from({ length: 1001 }, (_, i) => field(i, i === 1000 ? 'broken' : 'ok'));
  for (const full of [true, false]) {
    let requests = 0;
    const { check, run } = await fixture({
      fields: inventory(fields, (slice) => { requests++; return stories(full ? fields : slice); }),
      bookmarks: inventory([{ name: 'ok' }]),
    });
    const res = await check(rule('fieldIntegrity', { types: ['REF'], requireListed: true }));
    assert.equal(res.failed, 1);
    assert.equal(res.results[0].evidence.count, 1001);
    assert.equal(res.results[0].evidence.fields[0].target, 'broken');
    assert.equal(requests, full ? 1 : 11);
    const cross = (await run('read', { op: 'verse.crossReferences', args: { offset: 1000, limit: 1 } })).result;
    assert.equal(cross.total, 1001);
    assert.equal(cross.items[0].listed, false);
  }
});

const structuralMedia = { exact: false, requireCaption: false, requireCaptionBelow: false, requireSamePage: false };

test('the last list item, section and image participate even beyond the public preview limits', async () => {
  const lists = inventory(Array.from({ length: 1001 }, (_, i) => ({ level: 0, path: i === 1000 ? [] : [i] })));
  const sections = inventory(Array.from({ length: 101 }, (_, index) => ({
    index, pageSetup: { width: 8, height: index < 100 ? 11 : 0 },
  })));
  const images = inventory(Array.from({ length: 101 }, (_, i) => ({ properties: { alt: i === 100 ? '' : 'title' } })));
  const { check } = await fixture({ lists, sections, images });
  const result = await check(rule('listIntegrity', {}), rule('sectionGeometry', {}), rule('mediaAccessibility', structuralMedia));
  assert.deepEqual(result.results.map((r) => r.status), ['failed', 'failed', 'failed']);
  const [list, section, media] = result.results.map((r) => r.evidence);
  assert.deepEqual([list.itemCount, section.sectionCount, media.imageCount], [1001, 101, 101]);
});

test('failed, missing or inconsistent sources make only dependent decisions unknown', async () => {
  const { check } = await fixture({
    extract: async () => ({}),
    fields: inventory([1, 2], () => stories([field(1, 'ok')])), bookmarks: inventory([{ name: 'ok' }]),
    lists: inventory(Array(101).fill({ path: [1], level: 0 }), (_, offset) => offset ? { total: 150 } : {}),
    images: { list: async () => { throw Object.assign(new Error('images unavailable'), { code: 'NO_IMAGES' }); } },
  });
  const result = await check(
    rule('emptyCells', {}), rule('requiredText', { patterns: [{ text: 'A', min: 0, max: 0 }] }),
    rule('fieldIntegrity', {}), rule('listIntegrity', {}), rule('mediaAccessibility', structuralMedia),
    rule('counts', { field: 'paragraphs', expect: 12 }),
  );
  assert.deepEqual([result.passed, result.unknown, result.failed], [1, 5, 0]);
  assert.equal(result.results[0].evidence.code, 'INCOMPLETE_EXTRACT');
  assert.equal(result.results[2].evidence.code, 'INCOMPLETE_FIELDS');
  assert.equal(result.results[3].evidence.code, 'INCOMPLETE_PAGE');
  const media = await fixture({ images: { list: async () => { throw Object.assign(new Error('unavailable'), { code: 'NO_IMAGES' }); } } });
  const failure = await media.check(rule('mediaAccessibility', structuralMedia));
  assert.equal(failure.unknown, 1);
  assert.equal(failure.results[0].evidence.code, 'NO_IMAGES');
  assert.equal(result.results[5].ok, true);
});

test('missing bookmarks, partial story mirrors and a missing required table are not empty successes', async () => {
  const { check } = await fixture({
    fields: inventory([1], () => stories([field(1, 'ok')])),
    bookmarks: { list: async () => { throw new Error('bookmarks unavailable'); } },
  });
  const result = await check(rule('fieldIntegrity', { requireListed: true }),
    rule('tableLabels', { labels: ['A'], tableOrdinal: 1 }), rule('dateOrder', { tableOrdinal: 1 }));
  assert.deepEqual(result.results.map((r) => r.status), ['unknown', 'failed', 'failed']);
});

test('repeated field projections in different stories of one part cannot prove an independent count', async () => {
  const mirror = { fields: [field(1, 'ok')], partUri: '/word/document.xml' };
  const { check, run } = await fixture({
    fields: inventory([1, 2], () => ({ stories: [{ storyId: 'main', ...mirror }, { storyId: 'box', ...mirror }] })),
    bookmarks: inventory([{ name: 'ok' }]),
  });
  const { result } = await run('read', { op: 'verse.fields' });
  assert.equal(result.total, 2);
  assert.equal(result.coverage.distinctCandidates, 1);
  assert.equal(result.coverage.ambiguous, 1);
  const { results } = await check(rule('fieldIntegrity', { min: 2 }));
  assert.equal(results[0].status, 'unknown');
  assert.equal(results[0].evidence.code, 'AMBIGUOUS_FIELDS');
});

test('inconsistent zero-length pages and duplicate story rows fail closed', async () => {
  const { check } = await fixture({
    fields: inventory([1, 2], () => stories([field(1, 'ok'), field(1, 'ok')])),
    bookmarks: inventory([{ name: 'ok' }]),
    images: inventory([], () => ({ total: 2 })),
  });
  const result = await check(rule('fieldIntegrity', { min: 1 }), rule('mediaAccessibility', structuralMedia));
  assert.deepEqual(result.results.map((r) => r.evidence.code), ['INCOMPLETE_FIELDS', 'INCOMPLETE_PAGE']);
});

test('text occurrences are distinct from blocks and a partial projection cannot certify global absence', async () => {
  const { check } = await fixture({ extract: async () => ({ blocks: [{ nodeId: 'p', text: '占位占位 .+.+', type: 'paragraph' }] }) });
  const absence = { patterns: [{ text: '仅页眉', min: 0, max: 0 }] };
  const { results } = await check(
    rule('requiredText', { patterns: [{ text: '占位', max: 1 }, { text: '.+', min: 2 }] }, 'default'),
    rule('requiredText', { patterns: [{ text: '占.', regex: true, min: 2, max: 2 }] }, 'regex'),
    rule('requiredText', { patterns: [{ text: '占位', unit: 'blocks', max: 1 }] }, 'blocks'),
    rule('requiredText', absence, 'implicit'),
    rule('requiredText', { ...absence, scope: 'extracted' }, 'explicit'),
    rule('requiredText', { ...absence, scope: 'document' }, 'whole'),
    rule('requiredText', { patterns: [{ text: '(?=占)', regex: true }] }, 'zero'),
  );
  assert.deepEqual(results.map((r) => r.status), ['failed', 'passed', 'passed', 'unknown', 'passed', 'unknown', 'unknown']);
  assert.deepEqual(results[0].evidence.checks.map(({ count }) => count), [2, 2]);
  assert.equal(results[2].evidence.checks[0].count, 1);
  assert.equal(results[4].evidence.scope, 'sdk.extract');
  assert.equal(results[4].evidence.coversAllStories, false);
  assert.equal(results[5].evidence.code, 'INCOMPLETE_SCOPE');
});

test('outline exactness counts every heading, subsequences consume distinct occurrences', async () => {
  const titles = ['结论', '摘要', '正文', '结论'];
  const outline = titles.map((text, i) => ({ text, level: i === 2 ? 2 : 1 }));
  const { check } = await fixture({ info: async () => ({ revision: '0', outline }) });
  const items = ['摘要', '结论'];
  const { results } = await check(
    rule('outline', { items, exactOrder: true }, 'short'),
    rule('outline', { items, order: 'subsequence' }, 'partial'),
    rule('outline', { items: titles, order: 'exact' }, 'full'),
    rule('outline', { items: ['摘要', '摘要'] }, 'duplicate'),
    rule('outline', { items: [{ text: '正文', level: 1 }] }, 'level'),
    rule('outline', { items: ['正文', '摘要'], order: 'any' }, 'any'),
  );
  assert.deepEqual(results.map((r) => r.status), ['failed', 'passed', 'passed', 'failed', 'failed', 'passed']);
  assert.equal(results[0].evidence.headingCount, 4);
  assert.deepEqual(results[1].evidence.checks.map((item) => item.matchedIndex), [1, 3]);
  await assert.rejects(check(rule('outline', { items, exactOrder: true, order: 'any' })), /exactOrder/);
});

test('dates require actual calendar values and complete, explicitly bounded row ranges', async () => {
  const dates = ['时间', '2024年2月29日', '2026年2月28日', '2026年2月30日', '不是日期', '2023年2月28日'];
  const blocks = dates.map((v, row) => cell(0, 0, v, row));
  const { check } = await fixture({ extract: async () => ({ blocks }) });
  const date = (args, id) => rule('dateOrder', { tableOrdinal: 0, column: 0, ...args }, id);
  const { results } = await check(date({}, 'all'), date({ startRow: 1, endRow: 2 }, 'valid'),
    date({ startRow: 1 }, 'invalid'), date({ column: 8 }, 'absent'), date({ endRow: 9 }, 'overrun'));
  assert.deepEqual(results.map((r) => r.status), ['failed', 'passed', 'failed', 'failed', 'failed']);
  assert.equal(results[0].evidence.rowCount, 6);
  assert.deepEqual(results[2].evidence.invalid.map((i) => [i.row, i.reason]), [[3, 'INVALID_DATE'], [4, 'UNPARSED_DATE']]);
  assert.deepEqual(results[2].evidence.violations, [5]);
  await assert.rejects(check(date({ startRow: 2, endRow: 1 }, 'reversed')), /Invalid row range/);
});

test('half a twip covers storage rounding only; missing geometry is not a numeric mismatch', async () => {
  const setup = { pageSetup: { width: 8, height: 11 }, columns: { gap: 567 / 1440, count: 2, equalWidth: true } };
  const sections = inventory([
    { index: 0, ...setup, margins: { top: 1701 / 1440, gutter: 567 / 1440, bottom: 1, left: 1, right: 1 } },
    { index: 1, ...setup, margins: { top: 1701 / 1440, gutter: 0, bottom: 1, left: 1, right: 1 } },
    { index: 2, ...setup, margins: { top: 1 } }, { index: 3 },
  ]);
  const { check } = await fixture({ sections });
  const margin = (sectionIndex, gutter, id) => rule('sectionGeometry', { sectionIndex, margins: [{ sectionIndex, gutter }] }, id);
  const { results } = await check(
    rule('sectionGeometry', { sectionIndex: 0, margins: [{ sectionIndex: 0, top: 3 / 2.54, gutter: 1 / 2.54 }],
      columns: [{ sectionIndex: 0, count: 2, gap: 1 / 2.54, equalWidth: true }] }),
    margin(0, 568 / 1440, 'off'), margin(1, 1 / 2.54, 'zero'), margin(2, 0, 'missing'), margin(9, 0, 'absent'),
    rule('sectionGeometry', { sectionIndex: 3 }, 'incomplete'),
    rule('sectionGeometry', { sectionIndex: 0, columns: [{ sectionIndex: 0, count: 1 }] }, 'count'),
  );
  assert.deepEqual(results.map((r) => r.status), ['passed', 'failed', 'failed', 'unknown', 'failed', 'unknown', 'failed']);
  assert.equal(results[0].evidence.toleranceInches, 0.5 / 1440);
  assert.deepEqual(results[3].evidence.marginChecks[0].missing, ['gutter']);
  const edge = (delta, id) => rule('sectionGeometry', { sectionIndex: 0,
    margins: [{ sectionIndex: 0, left: 1 + delta / 1440 }] }, id);
  const boundary = await check(edge(0.5, 'edge'), edge(0.50001, 'outside'));
  assert.deepEqual(boundary.results.map((r) => r.status), ['passed', 'failed']);
});

test('absent format paths stay unknown; a proved mismatch is still a failure', async () => {
  const blocks = [{ nodeId: 'p', type: 'paragraph', text: 'line' }];
  const body = [{ paragraphIds: { paraId: 'p' }, paragraph: { props: { alignment: 'center' } } }];
  const { check } = await fixture({ extract: async () => ({ blocks }), get: async () => ({ body }) });
  const properties = { 'direct.line': 20 };
  const { results } = await check(
    rule('paragraphFormat', { items: [{ text: 'line', properties }] }, 'absent'),
    rule('paragraphFormat', { items: [{ properties: { ...properties, 'direct.alignment': 'left' } }] }, 'different'),
    rule('paragraphFormat', { items: [{ where: properties, min: 0, max: 0 }] }, 'predicate'),
  );
  assert.deepEqual(results.map((r) => r.status), ['unknown', 'failed', 'unknown']);
  assert.deepEqual(results[0].evidence.checks[0].missing[0].paths, ['direct.line']);
  assert.equal(results[0].evidence.checks[0].mismatches.length, 0);
});

test('CLI read reports rule failures without conflating them with transport failure', () => {
  const cli = fileURLToPath(new URL('../cli.mjs', import.meta.url));
  const file = fileURLToPath(new URL('../../docs/public/fixtures/word-compatibility/1-01-bold-italic.docx', import.meta.url));
  const request = { op, args: { rules: [rule('counts', { field: 'headings', min: 999 })] } };
  for (const [tool, input, expected] of [['read', request, 0], ['audit', { checks: [{ ...request, path: 'ok', expect: true }] }, 2]]) {
    const res = spawnSync(process.execPath, [cli, tool, file, JSON.stringify(input)], { encoding: 'utf8', windowsHide: true });
    assert.equal(res.status, expected, res.stderr);
    assert.equal(JSON.parse(res.stdout).result.ok, false);
  }
});
