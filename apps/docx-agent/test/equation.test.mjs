import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { setTimeout as delay } from 'node:timers/promises';
import { Hocuspocus } from '@hocuspocus/server';
import { SuperDocClient } from '@superdoc/sdk';
import xml from 'xml-js';
import { runFile, bindDocument } from '../src/index.mjs';
import { equationArgs, insertEquation } from '../src/equation.mjs';
import { checkEquations } from '../src/typesetting.mjs';
import { readPackage, descendants, textOf } from '../src/package-evidence.mjs';
import { fingerprint } from '../src/render-scope.mjs';

const op = 'verse.insertEquation';
const omml = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x+y</m:t></m:r></m:oMath>';
const rule = (args) => ({ id: 'math', kind: 'equations', args });
const check = (args) => ({ op: 'verse.acceptance', args: { rules: [rule(args)] }, path: 'ok', expect: true });

test('equation arguments reject ambiguous, unsupported, malformed and out-of-budget inputs before any write', async () => {
  const cases = [
    {}, { latex: 'x', omml }, { latex: 'x', placement: 'before' }, { latex: 'x', number: '1-<x>' },
    { latex: 'x', inline: { blockId: 'a', offset: -1 } }, { omml, number: '1', inline: { blockId: 'a', offset: 1 } },
    ...[' ', 'x_2_3', '\\frac{x}', 'x^', 'x}', '{{x}', '{}', '$x$', '\\begin{matrix}', '\\input{x}',
      '{'.repeat(28) + 'x' + '}'.repeat(28), 'x'.repeat(2049), 'x\u0000'].map((latex) => ({ latex })),
    ...[omml + omml, '<!DOCTYPE math>' + omml, omml.replace('/math', '/unknown'), omml.slice(0, -10),
      omml.replace('<m:r>', '<m:r malformed=1>'), omml.replace('x+y', '&foreign;'),
      omml.replace('x+y', '<w:t>bad</w:t>'), omml.replace('x+y', ' '), omml.replace('x+y', '&#x0;'),
      '<m:oMath/>', '<m:oMath><m:f/></m:oMath>', '<m:oMath><m:t>x</m:t></m:oMath>',
      '<m:oMath><m:r><m:t>x</m:t></m:r><w:fldSimple/></m:oMath>'].map((omml) => ({ omml })),
  ];
  for (const args of cases) assert.equal(equationArgs.safeParse(args).success, false, JSON.stringify(args));
  const receipt = await insertEquation({ insert: (args) => args }, { latex: 'x<y\\&z', expectedRevision: '17', inline: { blockId: 'a', offset: 0 } });
  assert.equal(receipt.expectedRevision, '17');
  assert.match(receipt.value, /&lt;/u);
  assert.match(receipt.value, /&amp;/u);
});

test('invalid formula or late binding cannot slip past batch preflight', async () => {
  const client = { describe: () => ({ operations: [{ id: 'doc.insert', mutates: true }] }),
    describeCommand: () => ({ operation: { id: 'doc.insert', params: [{ name: 'value' }] } }) };
  const doc = { info: () => ({ revision: 0 }), capabilities: { get: () => ({ operations: { insert: { available: true } } }) },
    insert: () => assert.fail('No edit expected') };
  const run = await bindDocument(client, doc);
  assert.equal((await run('catalog', { op })).result.mode, 'write');
  const batch = (second) => run('edit', {
    version: '0', steps: [{ op: 'insert', args: { value: 'prefix' } }, second],
    after: [{ op: 'verse.find', args: { text: 'prefix' }, path: 'total', expect: 1 }],
  });
  await assert.rejects(batch({ op, args: { latex: '\\frac{}' } }), /nonempty expression/u);
  await assert.rejects(batch({ op, bind: { latex: '0.value' } }), { code: 'INVALID_BINDING' });
  await assert.rejects(batch({ op, args: { latex: 'x' }, anchor: { text: 'abc' } }), { code: 'INVALID_BINDING' });
});

test('number evidence excludes math operands, prose, unrelated cells and ambiguous shared labels', () => {
  const math = '<m:oMath><m:r><m:t>f(1)</m:t></m:r></m:oMath>';
  const label = '<w:r><w:t>（2-3）</w:t></w:r>';
  const inspect = (body, count = 1) => checkEquations(rule({ min: count, max: count, requireNumbered: true }), {
    missing: [], parts: new Map([['word/document.xml', xml.xml2js('<document><body>' + body + '</body></document>').elements[0]]]),
  });
  assert.equal(inspect('<p>' + math + label + '</p>').status, 'passed');
  assert.equal(inspect('<p>' + math + '</p><p><r><t>See (1) in the text.</t></r></p>').status, 'failed');
  assert.equal(inspect('<tbl><tc><p>' + math + '</p></tc><tc><p>' + label + '</p></tc></tbl>').status, 'failed');
  assert.equal(inspect('<p>' + math + math + label + '</p>', 2).status, 'unknown');
  assert.equal(inspect('<p>' + math + math + label + '</p>').status, 'failed');
  assert.equal(inspect('<p><m:oMath/>' + label + '</p>').status, 'unknown');
});

test('SDK persists editable fractions, scripts, radicals, OMML and labels, both at a block and inside text', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'verse-equation-'));
  t.after(() => rm(dir, { recursive: true, force: true, maxRetries: 3 }));
  const source = join(dir, 'numbered.docx');
  const first = await runFile(null, 'edit', {
    version: 'new', output: source,
    steps: [
      { op: 'create.paragraph', args: { text: 'ABCD' } },
      { op, args: { latex: '\\frac{x_i^2+\\alpha}{\\sqrt{y}}', number: '1-1' } },
      { op, args: { omml, number: '1-2' } },
    ],
    after: [check({ min: 2, max: 2, requireNumbered: true, alignment: 'center' })],
  });
  const { result } = await runFile(source, 'read', { op: 'verse.find', args: { text: 'ABCD' } });
  const { blockId } = result.items[0].anchor;
  const output = join(dir, 'positioned.docx');
  const inserted = await runFile(source, 'edit', {
    version: first.version, output,
    steps: [
      { op, args: { omml, target: { kind: 'block', nodeType: 'paragraph', nodeId: blockId }, placement: 'before', alignment: 'left' } },
      { op, args: { latex: 'z', inline: { blockId, offset: 2 } } },
    ],
    after: [check({ min: 4, max: 4 })],
  });
  const pkg = await readPackage({ sourceFile: output, sourceVersion: inserted.version });
  const objects = descendants(pkg.parts.get('word/document.xml'), 'oMath');
  assert.deepEqual(objects.map(textOf), ['x+y', 'z', 'xi2+αy', 'x+y']);
  for (const node of ['f', 'sSubSup', 'rad']) assert.equal(descendants(objects[2], node).length, 1);
  const { rows } = checkEquations(rule({ min: 4 }), pkg).evidence;
  assert.equal(rows[0].actual.alignment, 'left');
  assert.equal(rows[1].actual.text, 'ABzCD');
  assert.deepEqual(rows.slice(2).map((row) => row.number), ['（1-1）', '（1-2）']);
  await assert.rejects(runFile(source, 'edit', {
    version: first.version, output: join(dir, 'rejected.docx'), steps: [{ op, args: { latex: 'z' } }],
    after: [check({ min: 3, requireNumbered: true })],
  }), { code: 'REOPEN_FAILED' });
  assert.deepEqual((await readdir(dir)).sort(), ['numbered.docx', 'positioned.docx']);
  assert.equal(await fingerprint(source), first.version);
});

test('collaborative formula edits reach the peer and persist as editable math in its exported snapshot', { timeout: 30000 }, async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'verse-equation-live-'));
  t.after(() => rm(dir, { recursive: true, force: true, maxRetries: 3 }));
  const server = new Hocuspocus({ address: '127.0.0.1', port: 0, quiet: true });
  const client = new SuperDocClient({ stateDir: join(dir, 'sdk'), startupTimeoutMs: 30000 });
  try {
    await server.listen();
    await client.connect();
    const seed = fileURLToPath(new URL('../../docs/public/fixtures/word-compatibility/1-01-bold-italic.docx', import.meta.url));
    const room = { providerType: 'hocuspocus', url: 'ws://127.0.0.1:' + server.address.port, documentId: 'native-math' };
    const doc = await client.open({ doc: seed, collaboration: { ...room, roomMode: 'create' } });
    const peer = await client.open({ collaboration: { ...room, roomMode: 'join' } });
    const run = await bindDocument(client, doc);
    const { version } = await run('read', { op: 'verse.overview' });
    const request = {
      version, steps: [{ op, args: { latex: '\\frac{a}{b}', number: '3-2' } }],
      after: [{ op: 'verse.find', args: { text: '（3-2）' }, path: 'total', expect: 1 }],
    };
    assert.equal((await run('edit', request)).checks.ok, true);
    await assert.rejects(run('edit', request), { code: 'STALE_REVISION' });
    for (let i = 0; i < 80 && !(await peer.getText({})).includes('（3-2）'); i++) await delay(50);
    assert.match(await peer.getText({}), /（3-2）/u);
    const snapshot = join(dir, 'peer.docx');
    assert.equal((await peer.save({ out: snapshot })).saved, true);
    const pkg = await readPackage({ sourceFile: snapshot, sourceVersion: await fingerprint(snapshot) });
    const objects = descendants(pkg.parts.get('word/document.xml'), 'oMath');
    assert.deepEqual(objects.map(textOf), ['ab']);
    assert.equal(descendants(objects[0], 'f').length, 1);
    assert.equal(checkEquations(rule({ min: 1, max: 1, requireNumbered: true }), pkg).status, 'passed');
    const live = await run('read', { op: 'verse.overview' });
    const composed = await run('edit', {
      version: live.version,
      steps: [{ op: 'verse.compose', args: { blocks: [
        { kind: 'paragraph', runs: [{ text: 'Series' }, { latex: 'a_n' }] },
        { kind: 'table', threeLine: true, cells: [['Head'], [{ runs: [{ latex: 'b_i' }] }]] },
        { kind: 'paragraph', text: 'SharedEnd' },
      ] } }],
      after: [{ op: 'verse.overview', path: 'counts.tables', expect: 1 }],
    });
    assert.equal(composed.checks.ok, true);
    for (let i = 0; i < 80 && !(await peer.getText({})).includes('SharedEnd'); i++) await delay(50);
    assert.match(await peer.getText({}), /SharedEnd/u);
    const second = join(dir, 'composed.docx');
    assert.equal((await peer.save({ out: second })).saved, true);
    const shared = await readPackage({ sourceFile: second, sourceVersion: await fingerprint(second) });
    assert.deepEqual(descendants(shared.parts.get('word/document.xml'), 'oMath').map(textOf), ['ab', 'an', 'bi']);
    const body = shared.parts.get('word/document.xml');
    assert.equal(descendants(body, 'tbl').length, 1);
    assert.equal(descendants(descendants(body, 'tbl')[0], 'oMath').length, 1);
    assert.match(textOf(body), /Bold and italic.*（3-2）.*Series.*SharedEnd/su);
    const current = await run('read', { op: 'verse.overview' });
    await run('edit', {
      version: current.version,
      steps: [
        { op: 'create.table', args: { rows: 1, columns: 2 } },
        { op: 'tables.setCellContent', bind: { nodeId: '0.table.nodeId' },
          args: { rowIndex: 0, columnIndex: 0, runs: [{ text: 'Draft' }, { latex: 'x_i' }] } },
        { op: 'tables.setCellContent', bind: { nodeId: '1.table.nodeId' },
          args: { rowIndex: 0, columnIndex: 0, runs: [{ text: 'FirstCell' }, { latex: 'd_i' }] } },
        { op: 'tables.setCellContent', bind: { nodeId: '2.table.nodeId' },
          args: { rowIndex: 0, columnIndex: 1, runs: [{ text: 'CellMath' }, { latex: 'c_k' }] } },
      ],
      after: [{ op: 'verse.overview', path: 'counts.tables', expect: 2 }],
    });
    for (let i = 0; i < 80 && !(await peer.getText({})).includes('CellMath'); i++) await delay(50);
    const third = join(dir, 'cell.docx');
    await peer.save({ out: third });
    const saved = await readPackage({ sourceFile: third, sourceVersion: await fingerprint(third) });
    const cells = descendants(saved.parts.get('word/document.xml'), 'tc');
    assert.equal(textOf(cells.at(-2)), 'FirstCelldi');
    const tc = cells.at(-1);
    assert.equal(textOf(tc), 'CellMathck');
    assert.equal(descendants(tc, 'oMath').length, 1);
    const latest = await run('read', { op: 'verse.overview' });
    const formatted = await run('edit', {
      version: latest.version,
      steps: [{ op: 'create.paragraph', args: { text: 'SharedProfile', formatProfile: {
        rPr: '<w:rPr><w:sz w:val="24"/></w:rPr>',
      } } }],
      after: [{ op: 'verse.find', args: { text: 'SharedProfile' }, path: 'total', expect: 1 }],
    });
    assert.equal(formatted.checks.ok, true);
    await peer.close({ discard: true });
    await doc.close({ discard: true });
  } finally {
    await client.dispose();
    await server.destroy();
  }
});
