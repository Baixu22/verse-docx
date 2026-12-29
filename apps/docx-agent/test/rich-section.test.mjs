import assert from 'node:assert/strict';
import test from 'node:test';
import { Hocuspocus } from '@hocuspocus/server';
import { SuperDocClient } from '@superdoc/sdk';
import { strToU8, zipSync } from 'fflate';
import xml from 'xml-js';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { mergeSection, copySection } from '../src/section-edits.mjs';
import { bindDocument, runFile } from '../src/index.mjs';
import { structure, element as w } from '../src/docx-structure.mjs';
import { attr, children, descendants, textOf } from '../src/package-evidence.mjs';

const text = (value) => ({ type: 'text', text: value });
const run = (value) => w('r', {}, [w('t', {}, [text(value)])]);
const code = (value) => w('r', {}, [w('instrText', {}, [text(value)])]);
const field = (fldCharType) => w('r', {}, [w('fldChar', { fldCharType })]);
const title = (value) => w('p', {}, [
  w('pPr', {}, [w('pStyle', { val: 'Heading1' })]),
  w('bookmarkStart', { name: 'Demo', id: 90 }), run(value), w('bookmarkEnd', { id: 90 }),
]);
const sha = (bytes) => createHash('sha256').update(bytes).digest('hex');

async function fixture(t) {
  const dir = await mkdtemp(join(tmpdir(), 'verse-rich-'));
  t.after(() => rm(dir, { recursive: true, force: true, maxRetries: 3 }));
  const file = join(dir, 'target.docx');
  const base = structure(await readFile(new URL('../../docs/public/fixtures/word-compatibility/11-01-inline-images.docx', import.meta.url)));
  const media = children(base.body, 'p').find((p) => descendants(p, 'drawing').length);
  const tail = children(base.body, 'sectPr');
  const imported = title('移入章节');
  const content = w('p', {}, [
    w('ins', { id: 21, author: 'Editor', date: '2026-12-28T00:00:00Z' }, [run('追踪内容')]),
    w('fldSimple', { instr: ' REF Demo ' }, [run('引用标题')]),
    field('begin'), code(' PAGEREF "De'), code('mo" '), field('separate'), run('25'), field('end'),
    w('hyperlink', { anchor: 'Demo' }, [run('跳转')]),
  ]);
  base.body.elements = [imported, content, media, ...tail];
  const bytes = base.pack();
  const original = title('合并目标');
  original.attributes['w14:paraId'] = '7CC50DB4';
  base.body.elements = [original, media, ...tail];
  const destination = base.pack();
  await writeFile(file, destination);
  const args = { heading: '移入章节', source: { data: Buffer.from(bytes).toString('base64'), sha256: sha(bytes) },
    target: { kind: 'block', nodeType: 'heading', nodeId: '7CC50DB4' } };
  const spec = { op: 'blocks.copySection', args };
  const check = (expect) => ({ op: 'verse.find', args: { text: '移入章节' }, path: 'total', expect });
  return { dir, file, bytes, destination, spec, check, drawings: descendants(media, 'drawing').length };
}

test('notes and chart workbooks remain linked after three section imports and an SDK save', async (t) => {
  const { dir, file, destination, spec } = await fixture(t);
  const output = join(dir, 'assembled.docx');
  const steps = [], after = [];
  const workbook = zipSync({ 'xl/workbook.xml': strToU8('<workbook/>') });
  for (const [name, heading] of [['9-06-footnotes', 'Footnotes'], ['9-07-endnotes', 'Endnote references'],
    ['13-01-charts', 'Column, bar, line and area']]) {
    const pkg = structure(await readFile(new URL('../../docs/public/fixtures/word-compatibility/' + name + '.docx', import.meta.url)));
    if (name === '13-01-charts') {
      const patch = (path, close, payload) => {
        pkg.files[path] = strToU8(new TextDecoder().decode(pkg.files[path]).replace(close, payload + close));
      };
      patch('word/charts/chart1.xml', '</c:chartSpace>', '<c:externalData r:id="sheet"/>');
      patch('[Content_Types].xml', '</Types>', '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>');
      pkg.files['word/charts/_rels/chart1.xml.rels'] = strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="sheet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/book.xlsx"/></Relationships>');
      pkg.files['word/embeddings/book.xlsx'] = workbook;
    }
    const bytes = pkg.pack();
    const source = { data: Buffer.from(bytes).toString('base64'), sha256: sha(bytes) };
    steps.push({ op: spec.op, args: { ...spec.args, heading, source } });
    after.push({ op: 'verse.find', args: { text: heading }, path: 'total', expect: 1 });
  }
  await runFile(file, 'edit', { version: sha(destination), output, steps, after });
  const { body, files } = structure(await readFile(output));
  const parse = (path) => xml.xml2js(new TextDecoder().decode(files[path]));
  for (const kind of ['footnote', 'endnote']) {
    const refs = descendants(body, kind + 'Reference');
    assert.ok(refs.length >= 2);
    const notes = descendants(parse('word/' + kind + 's.xml'), kind);
    for (const ref of refs) assert.ok(notes.some((n) => attr(n, 'id') === attr(ref, 'id') && textOf(n).trim()));
  }
  const charts = descendants(body, 'chart');
  assert.equal(charts.length, 4);
  const rels = descendants(parse('word/_rels/document.xml.rels'), 'Relationship');
  for (const chart of charts) {
    const rel = rels.find((r) => attr(r, 'Id') === attr(chart, 'id'));
    assert.ok(files['word/' + attr(rel, 'Target')]);
  }
  assert.equal(attr(descendants(parse('word/charts/chart1.xml'), 'externalData')[0], 'id'), 'sheet');
  assert.equal(attr(descendants(parse('word/charts/_rels/chart1.xml.rels'), 'Relationship')[0], 'Target'), '../embeddings/book.xlsx');
  assert.deepEqual(files['word/embeddings/book.xlsx'], workbook);
});

async function verify(file, copies, drawings) {
  const { body, files } = structure(await readFile(file));
  const names = descendants(body, 'bookmarkStart').map((n) => attr(n, 'name')).sort();
  assert.deepEqual(names, ['Demo', ...Array.from({ length: copies }, (_, i) => 'Demo_v' + (i + 1))]);
  assert.equal(descendants(body, 'drawing').length, (copies + 1) * drawings);
  assert.equal(Object.keys(files).filter((k) => k.includes('grid-verse')).length, copies);
  assert.equal(descendants(body, 'ins').length, copies);
  const fields = descendants(body, 'instrText').map(textOf).join('');
  for (const name of names.slice(1)) {
    assert.ok(fields.includes('PAGEREF "' + name + '"'));
    assert.ok(descendants(body, 'fldSimple').some((f) => attr(f, 'instr').trim() === 'REF ' + name));
    assert.ok(descendants(body, 'hyperlink').some((f) => attr(f, 'anchor') === name));
  }
}

test('two copies survive save and reopen with separate bookmarks, references, changes and image relationships', async (t) => {
  const { dir, file, destination, spec, check, drawings } = await fixture(t);
  const output = join(dir, 'output.docx');
  await runFile(file, 'edit', { version: sha(destination), output, steps: [spec, spec], after: [check(2)] });
  await verify(output, 2, drawings);
  assert.equal(sha(await readFile(file)), sha(destination));
});

test('a second collaborator exports the merged image, fields, bookmark links and tracked change', { timeout: 60000 }, async (t) => {
  const { dir, file, spec, check, drawings } = await fixture(t);
  const server = new Hocuspocus({ address: '127.0.0.1', port: 0, quiet: true });
  const client = new SuperDocClient({ stateDir: dir, startupTimeoutMs: 30000 });
  await server.listen();
  try {
    await client.connect();
    const room = { providerType: 'hocuspocus', url: 'ws://127.0.0.1:' + server.address.port, documentId: 'rich-copy' };
    const doc = await client.open({ doc: file, collaboration: { ...room, roomMode: 'create' } });
    const peer = await client.open({ collaboration: { ...room, roomMode: 'join' } });
    const bound = await bindDocument(client, doc);
    const { version } = await bound('read', { op: 'verse.overview' });
    await bound('edit', { version, steps: [spec], after: [check(1)] });
    const out = join(dir, 'peer.docx');
    assert.equal((await peer.save({ out: out, mode: 'review-preserving' })).saved, true);
    await verify(out, 1, drawings);
  } finally {
    await client.dispose();
    await server.destroy();
  }
});

test('dangling ranges and changes during export leave the destination untouched', async (t) => {
  const { spec: { args }, bytes, destination } = await fixture(t);
  for (const kind of ['bookmarkEnd', 'fldChar', 'commentRangeStart']) {
    const pkg = structure(bytes);
    const [p, content] = children(pkg.body, 'p');
    if (kind === 'bookmarkEnd') p.elements.pop();
    else if (kind === 'fldChar') content.elements.splice(-2, 1);
    else p.elements.push(w('commentRangeStart', { id: 2 }));
    assert.throws(() => mergeSection(pkg.pack(), destination, args), { code: 'INCOMPLETE_FRAGMENT' });
  }
  const doc = { blocks: { list: () => ({ blocks: [args.target], total: 1 }) }, info: () => ({ revision: '1' }),
    replaceFile: () => assert.fail('stale merge') };
  await assert.rejects(copySection(doc, { ...args, expectedRevision: '0' }, () => destination), { code: 'STALE_REVISION' });
});
