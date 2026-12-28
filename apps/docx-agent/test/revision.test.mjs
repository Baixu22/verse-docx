import test from 'node:test';
import { Hocuspocus } from '@hocuspocus/server';
import { SuperDocClient } from '@superdoc/sdk';
import assert from 'node:assert/strict';
import { mkdtemp, rm, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { bindDocument, problem, runFile } from '../src/index.mjs';
import { withSession } from '../src/files.mjs';
import { runLocal } from '../src/local.mjs';
import { encode } from '../src/report.mjs';
import { fingerprint } from '../src/render-scope.mjs';
import { structure, element as w, paragraphText } from '../src/docx-structure.mjs';
import { attr, child, children, descendants } from '../src/package-evidence.mjs';
import { checkFooterPages } from '../src/pdf-renderer.mjs';
import { rebuildToc, staticEntries } from '../src/static-toc.mjs';
import xml from 'xml-js';
import { ruleArgs } from '../src/acceptance-contracts.mjs';
import { checkParagraphFormat, checkSections } from '../src/acceptance-evidence.mjs';
import { checkRunning, checkTypography } from '../src/typesetting.mjs';
import { splitDocument } from '../src/section-edits.mjs';
import { refreshToc } from '../src/toc-refresh.mjs';

const heading = (text) => ({ kind: 'heading', level: 1, text });
const paragraph = (text) => ({ kind: 'paragraph', text });
const compose = (...blocks) => ({ op: 'verse.compose', args: { blocks } });
const find = (text, expect = 1) => ({ op: 'verse.find', args: { text }, path: 'total', expect });
const table = { kind: 'table', cells: [['名称', '数值'], ['张三', '1']] };
const checks = (rules) => ({ op: 'verse.acceptance', args: { rules }, path: 'ok', expect: true });
const rule = (kind, args) => ({ kind, id: kind, args });
async function folder(t) {
  const path = await mkdtemp(join(tmpdir(), 'verse-repair-'));
  t.after(() => rm(path, { recursive: true, force: true, maxRetries: 3 }));
  return path;
}

test('catalog shares story schemas, projects a batch and exports nullable inline switches', async () => {
  const spec = await runFile(null, 'catalog', { op: 'format.apply' });
  const params = spec.result.parameters.properties;
  assert.equal(params.in.$ref, '#/$defs/story');
  assert.ok(spec.result.$defs.story.oneOf.length > 1);
  for (const key of ['bold', 'italic', 'strike', 'vanish', 'webHidden'])
    assert.deepEqual(params.inline.properties[key].type, ['boolean', 'null']);
  assert.equal(JSON.parse(encode(spec)).truncated, undefined, 'schema length ' + JSON.stringify(spec).length);
  const fixture = fileURLToPath(new URL('../../docs/public/fixtures/word-compatibility/1-01-bold-italic.docx', import.meta.url));
  const bound = await runFile(fixture, 'catalog', { op: 'format.apply' });
  assert.equal(JSON.parse(encode(bound)).truncated, undefined, 'file schema length ' + JSON.stringify(bound).length);
  const { result } = await runFile(null, 'catalog', { ops: ['format.apply', 'tables.clearShading'], path: 'mode' });
  assert.deepEqual(result.items.map((r) => r.value), ['write', 'write']);
  const target = await runFile(null, 'catalog', { op: 'tables.clearShading', path: 'parameters.properties.target' });
  assert.deepEqual(target.result.oneOf[1].required, ['tableOrdinal']);
});

test('skipped NO_OP keeps revision and bind positions, strict mode and concurrent changes fail', async () => {
  let revision = 0, concurrent = false;
  const client = {
    describe: async () => ({ operations: [{ id: 'doc.tables.setFoo', mutates: true }] }),
    describeCommand: async ({ operationId }) => ({ operation: { id: operationId, params: [{ name: 'value' }] } }),
  };
  const doc = {
    info: async () => ({ revision }),
    capabilities: { get: async () => ({ operations: { 'tables.setFoo': { available: true } } }) },
    tables: { setFoo: async ({ value, expectedRevision }) => {
      assert.equal(expectedRevision, String(revision));
      if (value === 'same') {
        if (concurrent) revision++;
        throw Object.assign(new Error('already applied'), { code: 'NO_OP', details: { schemaCommand: 'superdoc describe' } });
      }
      revision++;
      return { value };
    } },
    query: { match: async () => ({}) },
    extract: async () => ({ blocks: [] }),
  };
  const run = await bindDocument(client, doc);
  const set = (value) => ({ op: 'tables.setFoo', args: { value } });
  const after = [{ op: 'verse.content', path: 'total', expect: 0 }];
  const result = await run('edit', { version: '0', steps: [set('new'), set('same'), set('next'),
    { op: 'tables.setFoo', bind: { value: '2.value' } }], after });
  assert.equal(result.version, '3');
  assert.equal(result.skippedNoop, 1);
  assert.equal(result.applied.length, 3);
  const request = { version: '3', steps: [set('same')], after };
  await assert.rejects(run('edit', { ...request, onNoop: 'fail' }), (e) =>
    e.code === 'NO_OP' && !problem(e).details.schemaCommand);
  concurrent = true;
  await assert.rejects(run('edit', request), { code: 'STALE_REVISION' });
});

test('an idempotent SDK style write keeps the prior spacing edit after saving and reopening', async (t) => {
  const dir = await folder(t);
  const draft = join(dir, 'draft.docx'), output = join(dir, 'result.docx');
  const { version } = await runFile(null, 'edit', { version: 'new', output: draft,
    steps: [compose(heading('引言'))], after: [find('引言')] });
  const { result: { items: [{ nodeId, styleId }] } } = await runFile(draft, 'read', {
    op: 'verse.paragraphs', args: { text: '引言' },
  });
  const spacing = { op: 'format.paragraph.setSpacing', args: { blockId: nodeId, before: 120 } };
  const style = { op: 'styles.paragraph.setStyleRef', args: { target: { kind: 'block', nodeType: 'heading', nodeId }, styleId } };
  const response = await runFile(draft, 'edit', { version, output, steps: [spacing, style, style, spacing],
    after: [checks([rule('typography', { text: '引言', properties: { before: 120 } })])] });
  assert.ok(response.skippedNoop >= 1);
  assert.equal(response.applied.length + response.skippedNoop, 4);
  assert.equal(response.checks.ok, true);
  assert.equal(await fingerprint(output), response.version);
  assert.equal(await fingerprint(draft), version);
});

test('paragraph evidence uses typed paths, exact titles and distinct SDK and XML units', () => {
  const item = { text: '引言', max: 1, properties: { 'direct.spacing.before': 6, 'direct.spacing.line': 1.25 } };
  const rows = [{ text: '引言 2' }, { text: ' 引言 ', direct: { spacing: { before: 6, line: 1.25 } } }];
  const verify = (entry) => checkParagraphFormat(rule('paragraphFormat',
    ruleArgs.paragraphFormat.parse({ items: [entry] })), rows).status;
  assert.equal(verify(item), 'failed');
  assert.equal(verify({ ...item, match: 'equals' }), 'passed');
  assert.throws(() => verify({ ...item, properties: { 'spacing.before': 120 } }), /direct\./u);
  const pkg = { missing: [], parts: new Map(Object.entries({
    'word/document.xml': '<document><body><p><pPr><spacing before="120" after="0" line="300"/><jc val="both"/></pPr><r><rPr><b/></rPr><t>引言</t></r></p><sectPr><footerReference type="default" id="f"/></sectPr></body></document>',
    'word/_rels/document.xml.rels': '<Relationships><Relationship Id="f" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer.xml"/></Relationships>',
    'word/footer.xml': '<ftr><p><pPr><pStyle val="Footer"/></pPr><fldSimple instr=" PAGE "/></p></ftr>',
    'word/styles.xml': '<styles><style styleId="Footer"><pPr><jc val="center"/></pPr></style></styles>',
  }).map(([key, value]) => [key, xml.xml2js(value).elements[0]])) };
  const properties = { before: 120, after: 0, line: 300, alignment: 'justify', bold: true };
  const testType = (props) => checkTypography(rule('typography', { text: '引言', properties: props }), pkg).status;
  assert.equal(testType(properties), 'passed');
  assert.equal(testType({ ...properties, bold: false }), 'failed');
  const story = { sectionIndex: 0, area: 'footer', variant: 'default', alignment: 'center', pageField: true };
  assert.equal(checkRunning(rule('runningStories', { items: [story] }), pkg).status, 'passed');
  const sections = [{ index: 0, missing: [], geometry: { valid: true }, pageSetup: { width: 11906 / 1440, height: 16838 / 1440 } }];
  const page = (pageWidth) => checkSections(rule('sectionGeometry', { pageWidth, pageHeight: 297 / 25.4 }), sections);
  assert.equal(page(210 / 25.4).status, 'passed');
  assert.equal(page(8.5).status, 'failed');
});

test('live table IDs feed cell edits and three-line formatting, snapshot and published XML agree', async (t) => {
  const output = join(await folder(t), 'table.docx');
  await withSession(null, async (run) => {
    const seed = await run('edit', { version: '0', steps: [compose(heading('结果'), table)], after: [find('张三')] });
    const { result } = await run('read', { op: 'verse.tables' });
    const row = result.items[0], cell = row.cells[0];
    assert.ok(row.tableNodeId && cell.cellNodeId && cell.cellNodeId !== cell.blockIds[0]);
    const styled = await run('edit', { version: seed.version, steps: [
      { op: 'tables.setShading', args: { target: { tableOrdinal: 0, row: 0, column: 0 }, color: 'CCFFCC' } },
      { op: 'tables.setBorder', args: { target: { kind: 'block', nodeType: 'tableCell', nodeId: cell.cellNodeId },
        edge: 'right', lineStyle: 'single', lineWeightPt: 1, color: '000000' } },
    ], after: [find('张三')] });
    const after = [checks([rule('tableBorders', { tableOrdinal: 0, fontSizePt: 10.5 }),
      rule('tableShading', { tableOrdinal: 0 }),
      rule('tableStructure', { items: [{ tableOrdinal: 0, repeatHeaderRows: [0] }] })])];
    const edited = await run('edit', { version: styled.version, steps: [
      { op: 'tables.applyThreeLine', args: { target: { tableOrdinal: 0 }, fontSizePt: 10.5 } },
    ], after });
    assert.equal(edited.checks.ok, true);
    await assert.rejects(run('save', { output, version: seed.version, after }), { code: 'STALE_REVISION' });
    const saved = await run('save', { output, version: edited.version, after });
    assert.equal(await fingerprint(output), saved.sha256);
  });
});

test('section export, copy and deletion preserve the next heading across a table', async (t) => {
  const dir = await folder(t);
  const source = join(dir, 'draft.docx'), output = join(dir, 'appendix.docx');
  const { version, changes } = await runFile(null, 'edit', { version: 'new', output: source, steps: [
    compose(heading('正文'), paragraph('保留'), heading('附录'), table, paragraph('摘录'), heading('致谢')),
  ], after: [find('摘录')] });
  assert.equal(changes.examples, undefined);
  const { result } = await runLocal(source, 'read', { op: 'sections.splitDocument', args: {
    version, output, heading: '附录', start: 1,
  } });
  assert.equal(await fingerprint(output), result.sha256);
  const { body } = structure(await readFile(output));
  assert.equal(children(body, 'tbl').length, 1);
  assert.equal(attr(child(child(body, 'sectPr'), 'pgNumType'), 'start'), '1');
  assert.deepEqual(children(body, 'p').map(paragraphText), ['附录', '摘录']);
  const saved = await runFile(source, 'edit', { version, steps: [
    { op: 'blocks.deleteSection', args: { heading: '附录' } },
  ], after: [find('摘录', 0), find('致谢'), { op: 'verse.tables', path: 'total', expect: 0 }] });
  assert.equal(saved.checks.ok, true);
  const { result: { items } } = await runFile(source, 'read', { op: 'verse.paragraphs', args: { text: '致谢' } });
  const copied = await runLocal(source, 'edit', { version, steps: [{ op: 'blocks.copySection', args: {
    heading: '附录', source: { path: output, sha256: result.sha256 },
    target: { kind: 'block', nodeType: 'heading', nodeId: items[0].nodeId }, placement: 'before',
  } }], after: [find('摘录', 2)] });
  assert.equal(copied.checks.ok, true);
  assert.equal(await fingerprint(source), version);
});

test('split retains the effective breaks and inherited footers on both sides of an omitted section', async (t) => {
  const source = join(await folder(t), 'draft.docx');
  await runFile(null, 'edit', { version: 'new', output: source, steps: [
    compose(heading('正文'), paragraph('前文'), heading('附录'), paragraph('补充'), heading('致谢')),
  ], after: [find('前文')] });
  const pkg = structure(await readFile(source));
  const original = children(pkg.body, 'p').map(paragraphText);
  const props = (name, width, id) => {
    const node = children(pkg.body, 'p').find((p) => paragraphText(p) === name);
    if (!child(node, 'pPr')) node.elements.unshift(w('pPr'));
    const pr = child(node, 'pPr');
    (pr.elements ??= []).push(w('sectPr', {}, [
      w('footerReference', { type: 'default', id }), w('pgSz', { w: width }),
    ]));
  };
  props('附录', 12000, 'A');
  props('补充', 10000, 'B');
  await writeFile(source, pkg.pack());
  const context = { sourceFile: source, sourceVersion: await fingerprint(source) };
  const result = await splitDocument(null, { heading: '附录', part: 'remainder', start: 2 }, context);
  const { body } = structure(Buffer.from(result.data, 'base64'));
  assert.deepEqual(children(body, 'p').map(paragraphText), original.filter((s) => !['附录', '补充'].includes(s)));
  const sections = descendants(body, 'sectPr');
  assert.equal(sections.length, 2);
  assert.equal(attr(child(sections[0], 'pgSz'), 'w'), '12000');
  assert.equal(attr(child(sections[0], 'pgNumType'), 'start'), '2');
  assert.deepEqual(sections.map((s) => attr(child(s, 'footerReference'), 'id')), ['A', 'B']);
  for (const closing of [[], [w('sectPr')]]) {
    pkg.body.elements = [...children(pkg.body, 'p'), ...closing];
    await writeFile(source, pkg.pack());
    const tail = await splitDocument(null, { heading: '致谢', start: 1 },
      { sourceFile: source, sourceVersion: await fingerprint(source) });
    const final = structure(Buffer.from(tail.data, 'base64')).body;
    assert.equal(attr(child(child(final, 'sectPr'), 'pgNumType'), 'start'), '1');
  }
});

test('a peer sees section copies, three-line borders and deletion across a table', { timeout: 60000 }, async (t) => {
  const dir = await folder(t);
  const file = join(dir, 'draft.docx');
  await runFile(null, 'edit', { version: 'new', output: file, steps: [
    compose(heading('正文'), paragraph('保留'), heading('附录'), table, heading('致谢')),
  ], after: [find('张三')] });
  const server = new Hocuspocus({ address: '127.0.0.1', port: 0, quiet: true });
  const client = new SuperDocClient({ stateDir: dir, startupTimeoutMs: 30000 });
  await server.listen();
  try {
    await client.connect();
    const room = { providerType: 'hocuspocus', url: 'ws://127.0.0.1:' + server.address.port, documentId: 'live-sections' };
    const doc = await client.open({ doc: file, collaboration: { ...room, roomMode: 'create' } });
    const peer = await client.open({ collaboration: { ...room, roomMode: 'join' } });
    const owner = { exportSnapshot: async ({ doc, output }) => {
      assert.equal((await doc.save({ out: output, mode: 'review-preserving' })).saved, true);
    } };
    const run = await bindDocument(client, doc, owner);
    const inspect = await bindDocument(client, peer, owner);
    const split = await run('read', { op: 'sections.splitDocument', args: { heading: '附录' } });
    const { data, sha256 } = split.result;
    const after = [checks([rule('tableBorders', { tableOrdinal: 0 })])];
    const formatted = await run('edit', { version: split.version, steps: [
      { op: 'tables.applyThreeLine', args: { target: { tableOrdinal: 0 } } },
    ], after });
    assert.ok((await inspect('audit', { checks: after })).result.ok);
    await run('edit', { version: formatted.version, steps: [
      { op: 'blocks.deleteSection', args: { heading: '附录' } },
    ], after: [find('张三', 0), find('致谢')] });
    assert.equal((await inspect('read', { op: 'verse.tables' })).result.total, 0);
    const last = await run('read', { op: 'verse.paragraphs', args: { text: '致谢' } });
    await run('edit', { version: last.version, steps: [{ op: 'blocks.copySection', args: {
      heading: '附录', source: { data, sha256 }, placement: 'before',
      target: { kind: 'block', nodeType: 'heading', nodeId: last.result.items[0].nodeId },
    } }], after: [find('张三'), find('致谢')] });
    assert.equal((await inspect('read', { op: 'verse.tables' })).result.total, 1);
  } finally {
    await client.dispose();
    await server.destroy();
  }
});

test('JSON lines keep one document alive and isolate malformed requests', (t) => {
  const cli = fileURLToPath(new URL('../cli.mjs', import.meta.url));
  const input = [{ tool: 'read', request: { op: 'verse.overview' } }, null,
    { tool: 'edit', request: { version: '0', steps: [compose(paragraph('中文会话'))], after: [find('中文会话')] } },
    { tool: 'read', request: { op: 'verse.find', args: { text: '中文会话' }, path: 'total' } }];
  const proc = spawnSync(process.execPath, [cli, 'session', '--new'], {
    input: input.map((r) => r ? JSON.stringify(r) : 'bad json').join('\n'), encoding: 'utf8', windowsHide: true,
  });
  assert.equal(proc.status, 0, proc.stderr);
  const messages = proc.stdout.trim().split('\n').map((line) => JSON.parse(line));
  assert.equal(messages[0].version, '0');
  assert.equal(messages[1].code, 'INVALID_REQUEST');
  assert.equal(messages[2].checks.ok, true);
  assert.equal(messages[2].version, messages[3].version);
  assert.equal(messages[3].result, 1);
});

test('static links support a tab within a single run and keep malformed rows visible to verification', () => {
  const data = (text) => w('t', {}, [{ type: 'text', text }]);
  const entry = (page) => w('p', {}, [w('hyperlink', { anchor: 'chapter' }, [
    w('r', {}, [data('Chapter'), w('tab'), data(page)]),
  ])]);
  const entries = staticEntries(w('body', {}, [entry('4'), entry('?')]));
  assert.deepEqual(entries.map(({ text, pageNumber }) => [text, pageNumber]), [['Chapter', '4'], ['Chapter', '?']]);
});

test('rebuilding tracked simple contents removes hidden tabs, follows bookmarks and honors pass limits', async (t) => {
  const file = join(await folder(t), 'toc.docx');
  await runFile(null, 'edit', { version: 'new', output: file,
    steps: [compose(heading('摘要'), paragraph('目录'), heading('引言'), paragraph('正文'))], after: [find('引言')] });
  const source = structure(await readFile(file));
  const title = children(source.body, 'p').find((n) => paragraphText(n) === '目录');
  source.body.elements.splice(source.body.elements.indexOf(title) + 1, 0, w('p', {}, [w('ins', {},
    [w('fldSimple', { instr: 'TOC' }, [w('r', {}, [w('rPr', {}, [w('vanish'), w('webHidden')]), w('tab')])])])]));
  const original = source.pack();
  const withReference = structure(original);
  const bodyStart = withReference.body.elements.findIndex((p) => paragraphText(p) === '引言');
  withReference.body.elements.splice(bodyStart, 0, w('p', {}, [w('r', {}, [
    w('t', {}, [{ type: 'text', text: '参见正文' }]), w('instrText', {}, [{ type: 'text', text: ' PAGEREF Ref ' }]),
  ])]));
  const preserved = structure(rebuildToc(withReference.pack(), { title: '目录', tabPosition: 8300 }));
  assert.ok(children(preserved.body, 'p').some((p) => paragraphText(p) === '参见正文'));
  const all = rebuildToc(original, { title: '目录', beforeHeading: '引言' });
  assert.deepEqual(staticEntries(structure(all).body).map((entry) => entry.text), ['摘要', '引言']);
  const rebuilt = rebuildToc(original, { title: '目录', beforeHeading: '引言', tabPosition: 8300, includeBeforeTitle: false });
  const { body } = structure(rebuilt);
  for (const key of ['webHidden', 'vanish', 'fldSimple']) assert.equal(descendants(body, key).length, 0);
  const tab = descendants(body, 'tab').find((n) => attr(n, 'leader') === 'dot');
  assert.equal(attr(tab, 'pos'), '8300');
  assert.equal(attr(tab, 'val'), 'right');
  await writeFile(file, rebuilt);
  let calls = 0;
  const manifest = async (path, sourceSha256) => {
    const entries = staticEntries(structure(await readFile(path)).body);
    calls++;
    return { exact: true, sourceSha256, pdf: { pages: 7, sha256: 'test' },
      toc: [{ index: 1, static: true, entries }],
      paragraphs: [{ paragraphIndex: 4, text: '引言', outlineLevel: 1 }],
      bookmarks: [{ name: entries[0].targets[0], story: '1', paragraphIndex: 4, page: 6, adjustedPage: Math.min(4, calls + 1) }] };
  };
  await assert.rejects(refreshToc(file, manifest, { maxPasses: 2 }), { code: 'TOC_NOT_CONVERGED' });
  calls = 0;
  assert.equal((await refreshToc(file, manifest, { maxPasses: 5 })).passes, 4);
  assert.equal(staticEntries(structure(await readFile(file)).body)[0].pageNumber, '4');
});

test('footer evidence verifies the cover and catches repeated and missing numbers', () => {
  const spec = rule('footerPageNumbers', { firstPage: 2, blankBefore: true, start: 2 });
  const pages = [1, 2, 3].map((page) => ({ page, heightPt: 840 }));
  const pdfLines = pages.map(({ page }) => ({ page, topPt: 810, text: String(page) }));
  const check = (lines) => checkFooterPages(spec, { pages, pdf: { pages: 3 }, pdfLines: lines }).status;
  assert.equal(check(pdfLines.slice(1)), 'passed');
  const outOfBounds = rule('footerPageNumbers', { firstPage: 4, blankBefore: true });
  assert.equal(checkFooterPages(outOfBounds, { pages, pdf: { pages: 3 }, pdfLines: [] }).status, 'failed');
  assert.equal(check(pdfLines), 'failed');
  assert.equal(check(pdfLines.slice(1, 2)), 'failed');
  assert.equal(check([...pdfLines.slice(1), pdfLines[1]]), 'failed');
});
