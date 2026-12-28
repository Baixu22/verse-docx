import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { tmpdir } from 'node:os';
import xml from 'xml-js';
import { createHash } from 'node:crypto';
import { zipSync, unzipSync, strToU8, strFromU8 } from 'fflate';
import { blankTemplate } from '../src/template.mjs';
import { encode, projectRule } from '../src/report.mjs';
import { convertMath } from '../src/math-conversion.mjs';
import { runFile, compileThesisPlan, profileToRules } from '../src/index.mjs';
import { runLocal } from '../src/local.mjs';
import { attr, child, descendants, readPackage, textOf } from '../src/package-evidence.mjs';
import { checkTypography } from '../src/typesetting.mjs';
import { checkCitations } from '../src/numbering.mjs';

const readJson = async (path) => JSON.parse(await readFile(path, 'utf8'));
async function directory(t) {
  const dir = await mkdtemp(join(tmpdir(), 'verse-authoring-'));
  t.after(() => rm(dir, { recursive: true, force: true, maxRetries: 3 }));
  return dir;
}

test('late failures survive evidence projection and overflow, including nested audit results', async (t) => {
  const rows = Array.from({ length: 90 }, (_, i) => ({
    id: i, actual: '字'.repeat(120), missing: [], different: i >= 86 ? ['line'] : [], sources: { line: 'direct' },
  }));
  const rule = { id: 'body', kind: 'typography', status: 'failed', evidence: { rows } };
  const compact = projectRule(rule, {});
  assert.deepEqual(compact.evidence.rows.map((row) => row.id), [0, 1, 86, 87, 88, 89]);
  assert.equal(compact.evidence.rows[0].sources, undefined);
  assert.equal(projectRule(rule, { debug: true }).evidence.rows[1].sources.line, 'direct');
  assert.equal(projectRule(rule, { evidenceMode: 'full' }).evidence.rows.length, 90);
  assert.equal(projectRule(rule, { evidenceMode: 'summary' }).evidence.rowsProblems, 4);
  assert.equal(projectRule(rule, { includeEvidence: false }).evidence, undefined);
  for (const results of [[rule], [{ status: 'failed', rules: [rule] }]]) {
    const input = { version: '42', result: { ok: false, failed: 1, passed: 0, unknown: 0, results } };
    const encoded = encode(input);
    assert.ok(encoded.length <= 8000);
    const result = JSON.parse(encoded);
    assert.equal(result.preview, undefined);
    assert.equal(result.version, '42');
    assert.equal(result.ok, false);
    assert.deepEqual(result.rules[0].failedItems.map((r) => r.id), [86, 87, 88]);
    t.after(() => rm(dirname(result.fullReportPath), { recursive: true, force: true }));
    assert.deepEqual(await readJson(result.fullReportPath), input);
  }
});

test('oversized SDK capabilities are not interpreted as a grouped catalog', async (t) => {
  const result = { operations: { insert: { available: true, description: 'x'.repeat(9000) } } };
  const summary = JSON.parse(encode({ version: '1', result }));
  t.after(() => rm(dirname(summary.fullReportPath), { recursive: true, force: true }));
  assert.deepEqual((await readJson(summary.fullReportPath)).result, result);
});

test('compact reports preserve late image failures and identify missing references on overflow', async (t) => {
  const images = Array.from({ length: 80 }, (_, i) => ({ imageId: i, status: i === 79 ? 'failed' : 'passed' }));
  const media = projectRule({ kind: 'mediaAccessibility', status: 'failed', evidence: { images } }, {});
  assert.deepEqual(media.evidence.images.map((row) => row.imageId), [0, 1, 79]);
  const citations = { id: 'cite', kind: 'citationCoverage', status: 'failed',
    evidence: { missingReferences: [31], uncitedReferences: [4], requireAllReferenced: false, cited: Array(4500).fill(1) } };
  const encoded = JSON.parse(encode({ version: '1', result: { ok: false, results: [media, citations] } }));
  t.after(() => rm(dirname(encoded.fullReportPath), { recursive: true, force: true }));
  assert.deepEqual(encoded.rules[0].failedItems, [images[79]]);
  assert.deepEqual(encoded.rules[1].failedItems, [{ reason: 'missingReferences', value: 31 }]);
});

test('late date, TOC, field and cell problems keep their locations, including on overflow', async (t) => {
  const date = { kind: 'dateOrder', status: 'failed', evidence: {
    rows: Array.from({ length: 10 }, (_, row) => ({ row })), violations: [9], invalid: [{ row: 10, reason: 'INVALID_DATE' }],
  } };
  const entries = [1, 2, 3, 4].map((index) => ({ index, status: index === 4 ? 'unknown' : 'passed' }));
  const fields = entries.map(({ index }) => ({ id: 'ref' + index, complete: false }));
  const cells = entries.map(({ index }) => ({ row: index, column: 2, ok: index < 4 }));
  const results = [date, { kind: 'toc', status: 'unknown', evidence: { entries } },
    { kind: 'fieldIntegrity', status: 'failed', evidence: { fields } },
    { kind: 'tableStructure', status: 'failed', evidence: { checks: [{ tableOrdinal: 7, ok: false, cells }] } },
  ].map((rule) => projectRule({ id: rule.kind, ...rule }, {}));
  assert.deepEqual(results[0].evidence.rows.map((r) => r.row), [0, 1, 9]);
  assert.deepEqual(results[1].evidence.entries.map((r) => r.index), [1, 2, 4]);
  assert.equal(results[2].evidence.fields.length, 4);
  const report = JSON.parse(encode({ version: '3', result: { ok: false, results }, pad: ' '.repeat(8500) }));
  t.after(() => rm(dirname(report.fullReportPath), { recursive: true, force: true }));
  assert.deepEqual(report.rules[0].failedItems.map((r) => r.row), [9, 10]);
  assert.deepEqual(report.rules[3].failedItems, [{ tableOrdinal: 7, row: 4, column: 2, ok: false }]);
});

test('template rules remap final margins to section zero without changing source rules', () => {
  const profile = { formatVersion: 1, sourceSha256: 'a'.repeat(64), samples: {}, sections: [
    { sectionIndex: 0, margins: { left: 1.5 } }, { sectionIndex: 1, margins: { left: 1.25 } },
  ] };
  assert.deepEqual(profileToRules({ profile, sectionMode: 'template' }).rules[0].args.margins, [{ sectionIndex: 0, left: 1.25 }]);
  assert.deepEqual(profileToRules({ profile }).rules[0].args.margins, [{ sectionIndex: 0, left: 1.5 }, { sectionIndex: 1, left: 1.25 }]);
});

test('a blank template resolves inherited headers and keeps only the final footer and its dependencies', () => {
  const reference = (type, id) => '<w:' + type + 'Reference w:type="default" r:id="' + id + '"/>';
  const link = (id, kind) => '<Relationship Id="' + id + '" Type="doc/' + kind + '" Target="' + id + '.xml"/>';
  const bytes = zipSync({
    '[Content_Types].xml': strToU8('<Types/>'),
    '_rels/.rels': strToU8('<Relationships><Relationship Type="doc/officeDocument" Target="word/document.xml"/></Relationships>'),
    'word/document.xml': strToU8('<w:document><w:body><w:p><w:pPr><w:sectPr>' + reference('header', 'h') +
      reference('footer', 'old') + '</w:sectPr></w:pPr><w:r><w:t>Original</w:t></w:r></w:p><w:sectPr>' +
      reference('footer', 'f') + '</w:sectPr></w:body></w:document>'),
    'word/_rels/document.xml.rels': strToU8('<Relationships>' + link('h', 'header') + link('old', 'footer') +
      link('f', 'footer') + '</Relationships>'),
    'word/h.xml': strToU8('<w:hdr/>'), 'word/f.xml': strToU8('<w:ftr/>'), 'word/old.xml': strToU8('<w:ftr/>'),
    'word/media/unused.png': new Uint8Array([1]),
  });
  const parts = unzipSync(blankTemplate(bytes, createHash('sha256').update(bytes).digest('hex')));
  const body = strFromU8(parts['word/document.xml']);
  assert.match(body, /w:headerReference.*r:id="h"/u);
  assert.match(body, /w:footerReference.*r:id="f"/u);
  assert.doesNotMatch(body, /Original|old/u);
  assert.ok(parts['word/h.xml'] && parts['word/f.xml']);
  assert.equal(parts['word/old.xml'], undefined);
  assert.equal(parts['word/media/unused.png'], undefined);
});

function fixture(body) {
  const parse = (source) => xml.xml2js(source).elements[0];
  return { missing: [], parts: new Map([
    ['word/document.xml', parse('<w:document><w:body>' + body + '</w:body></w:document>')],
    ['word/styles.xml', parse('<w:styles><w:style w:styleId="H"><w:rPr><w:rFonts w:asciiTheme="minorAscii" w:eastAsia="黑体"/></w:rPr></w:style></w:styles>')],
    ['word/theme/theme1.xml', parse('<a:theme><a:fontScheme><a:minorFont><a:latin typeface="Sample"/></a:minorFont></a:fontScheme></a:theme>')],
  ]) };
}

test('exact, prefix, substring, style, and ID selectors resolve theme fonts only for the scripts in a run', () => {
  const pkg = fixture('<w:p w14:paraId="A"><w:pPr><w:pStyle w:val="H"/></w:pPr><w:r><w:t>导论</w:t></w:r></w:p>' +
    '<w:p w14:paraId="B"><w:pPr><w:pStyle w:val="H"/></w:pPr><w:r><w:t>ABC</w:t></w:r></w:p>' +
    '<w:p w14:paraId="C"><w:r><w:t>导论正文</w:t></w:r></w:p>');
  const check = (selector, properties = { ascii: 'Sample', eastAsia: '黑体' }) =>
    checkTypography({ kind: 'typography', args: { ...selector, properties } }, pkg);
  assert.equal(check({ text: '  导论 ' }).status, 'passed');
  assert.equal(check({ text: '导论', match: 'startsWith' }).status, 'unknown');
  assert.equal(check({ text: '论', match: 'includes' }).evidence.rows.length, 2);
  assert.equal(check({ nodeIds: ['A', 'missing'] }).status, 'unknown');
  const result = check({ styleId: 'H' });
  assert.equal(result.status, 'passed');
  assert.deepEqual(result.evidence.rows.map((row) => row.notApplicable), [['ascii'], ['eastAsia']]);
  assert.equal(result.evidence.rows[1].actual.ascii, 'Sample');
  assert.equal(check({ nodeIds: ['B'] }, { ascii: 'Wrong' }).evidence.rows[0].suggestedFix.op, 'format.apply');
  pkg.parts.delete('word/theme/theme1.xml');
  assert.equal(check({ text: 'ABC' }).status, 'unknown');
});

test('numbered titles, excluded brackets and a superscript spanning multiple runs', () => {
  const check = (heading, endStyle) => {
    const mark = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>';
    const pkg = fixture('<w:p w14:paraId="A"><w:r><w:t>[注][0,1]</w:t></w:r><w:r>' + mark +
      '<w:t>[1</w:t></w:r><w:r>' + (endStyle ? mark : '') + '<w:t>]</w:t></w:r></w:p>');
    return checkCitations({ kind: 'citationCoverage', args: { excludePatterns: ['^\\[0,1\\]$'], requireSuperscript: true } },
      [], [{ nodeId: 'A', text: '[注][0,1][1]' }, { text: heading }, { text: '[1] 书' }], pkg);
  };
  const result = check('六、参考文献', true);
  assert.equal(result.status, 'passed');
  assert.equal(result.evidence.ignored.length, 2);
  assert.equal(check('文献', true).evidence.reason, 'bibliography heading not found');
  assert.equal(check('参考文献', false).status, 'failed');
});

test('citation ranges keep their dash, original glyphs and run formatting through save and acceptance', async (t) => {
  const output = join(await directory(t), 'cite.docx');
  const saved = await runFile(null, 'edit', {
    version: 'new', output, steps: [{ op: 'verse.compose', args: { superscriptCitations: true, blocks: [
      { kind: 'paragraph', runs: [{ text: '数列' }, { latex: 'x_i^2' }, { text: '见［1' },
        { text: '］–[', bold: true }, { text: '2]。', italic: true }] },
      { kind: 'paragraph', text: '区间[0,1]' },
      { kind: 'heading', text: '参考文献', level: 1 },
      { kind: 'paragraph', text: '[1] 示例甲' }, { kind: 'paragraph', text: '[2] 示例乙' },
    ] } }], after: [{ op: 'verse.acceptance', path: 'ok', expect: true,
      args: { rules: [{ id: 'cite', kind: 'citationCoverage', args: {
        requireSuperscript: true, excludePatterns: ['^\\[0,1\\]$'],
      } }] } }],
  });
  const pkg = await readPackage({ sourceFile: output, sourceVersion: saved.version });
  const marked = descendants(pkg.parts.get('word/document.xml'), 'r').filter((r) =>
    attr(child(child(r, 'rPr'), 'vertAlign'), 'val') === 'superscript');
  assert.equal(marked.map(textOf).join(''), '［1］–[2]');
  assert.ok(child(child(marked[1], 'rPr'), 'b'));
  assert.ok(child(child(marked[2], 'rPr'), 'i'));
});

test('native math handles functions, limits, delimiters, text, cases, alignment and XML escapes in both paths', async () => {
  const expressions = ['\\sum_{i=1}^n a_i', 'a_1,\\dots,a_n', '\\sin x+\\log y+\\lim_{x\\to0}x',
    '\\left(\\mathbf{x}\\right)\\cdots\\text{数列}', '\\begin{cases}x&x<1\\\\y&x>1\\end{cases}',
    '\\begin{aligned}a&=b\\\\c&=d\\end{aligned}', 'x<y\\&z'].map((latex) => ({ latex }));
  for (const engine of ['js', undefined]) {
    const results = [...(await convertMath([...expressions, expressions[0]], engine)).values()];
    assert.equal(results.length, expressions.length);
    assert.match(results[0], /<m:nary>/u);
    assert.equal(textOf(xml.xml2js(results.at(-1))), 'x<y&z');
  }
});

test('one plan step saves 89 native expressions, including 37 across six three-line tables', async (t) => {
  const dir = await directory(t);
  const file = join(dir, 'composed.docx');
  const plan = compileThesisPlan({
    title: 'Example', superscriptCitations: true,
    abstracts: [{ heading: '摘要', text: '说明', keywordsLabel: '关键词：', separator: '；', keywords: ['数列'] }],
    sections: [{ heading: '1 引言', blocks: [
      { kind: 'paragraph', text: '文献[1]。' },
      ...Array.from({ length: 80 }, (_, i) => ({ kind: 'paragraph', text: '测试段落' + i })),
      ...Array.from({ length: 52 }, (_, i) => ({ kind: 'equation', args: { latex: '\\sum_{k=1}^n a_k', number: String(i + 1) } })),
      ...Array.from({ length: 6 }, (_, i) => ({ kind: 'table', threeLine: true, caption: '表' + i,
        cells: Array.from({ length: 9 }, (_, row) => Array.from({ length: 3 }, (_, col) =>
          row > 0 && i * 24 + (row - 1) * 3 + col < 37 ? { runs: [{ latex: 'a_n' }] } : '列' + col)) })),
    ] }], references: { heading: '六、参考文献', entries: ['[1] 来源'] },
  });
  assert.equal(plan.steps.length, 1);
  const result = await runFile(null, 'edit', {
    version: 'new', output: file, before: plan.before, steps: plan.steps,
    after: [...plan.after, ...plan.savedAfter, { op: 'verse.acceptance', path: 'ok', expect: true,
      args: { rules: [{ id: 'cite', kind: 'citationCoverage', args: { requireSuperscript: true } }] } }],
  });
  const pkg = await readPackage({ sourceFile: file, sourceVersion: result.version });
  const body = child(pkg.parts.get('word/document.xml'), 'body');
  assert.equal(descendants(body, 'oMath').length, 89);
  assert.equal(descendants(body, 'nary').length, 52);
  assert.equal(descendants(body, 'tbl').flatMap((table) => descendants(table, 'oMath')).length, 37);
  assert.equal(descendants(body, 'tblHeader').length, 6);
  assert.equal(descendants(body, 'tcBorders').length, 18);
  assert.equal(descendants(body, 'vertAlign').length, 1);
  for (const border of descendants(body, 'tblBorders')) {
    assert.equal(attr(child(border, 'top'), 'sz'), '12');
    assert.equal(attr(child(border, 'bottom'), 'sz'), '12');
    assert.equal(attr(child(border, 'insideV'), 'val'), 'nil');
  }
  for (const border of descendants(body, 'tcBorders')) assert.equal(attr(child(border, 'bottom'), 'sz'), '6');
  const { result: checked } = await runFile(file, 'read', { op: 'verse.acceptance', args: {
    rules: [{ id: 'math', kind: 'equations', args: { min: 89 } }],
  } });
  assert.equal(checked.results[0].evidence.rows.length, 2);
  assert.equal(checked.results[0].evidence.count, 89);
});

test('rich cells rebind the replacement table, and an equation follows a newly created paragraph', async (t) => {
  const output = join(await directory(t), 'bound.docx');
  const saved = await runFile(null, 'edit', {
    version: 'new', output, steps: [
      { op: 'create.table', args: { rows: 2, columns: 2 } },
      { op: 'tables.setCellText', args: { rowIndex: 0, columnIndex: 1, text: 'keep' }, bind: { nodeId: '0.table.nodeId' } },
      { op: 'tables.setCellContent', args: { rowIndex: 1, columnIndex: 0, runs: [
        { text: '值' }, { latex: 'x_i' }, { text: '2', script: 'superscript' },
      ] }, bind: { nodeId: '0.table.nodeId' } },
      { op: 'tables.setCellText', args: { rowIndex: 0, columnIndex: 0, text: 'head' }, bind: { nodeId: '2.table.nodeId' } },
      { op: 'create.paragraph', args: { text: 'here' } },
      { op: 'verse.insertEquation', args: { latex: 'x', spacing: { line: 360, lineRule: 'auto' } }, bind: { target: '4.paragraph' } },
    ], after: [{ op: 'verse.overview', path: 'counts.tables', expect: 1 }],
  });
  const pkg = await readPackage({ sourceFile: output, sourceVersion: saved.version });
  const body = child(pkg.parts.get('word/document.xml'), 'body');
  assert.deepEqual(descendants(body, 'tc').map(textOf), ['head', 'keep', '值xi2', '']);
  const equation = descendants(body, 'p').find((p) => textOf(p) === 'x');
  assert.equal(attr(descendants(equation, 'spacing')[0], 'line'), '360');
  assert.equal(attr(descendants(equation, 'ind')[0], 'firstLine'), '0');
  assert.equal(attr(descendants(equation, 'jc')[0], 'val'), 'center');
});

test('local CLI exports a reusable blank template, compiles fixed rules and validates a different title', async (t) => {
  const dir = await directory(t);
  const [source, profilePath, templatePath, rulesPath, output] = ['source.docx', 'profile.json', 'blank.docx', 'rules.json', 'out.docx'].map((n) => join(dir, n));
  const after = [{ op: 'verse.overview', path: 'counts.paragraphs', compare: 'gte', expect: 1 }];
  await runFile(null, 'edit', { version: 'new', output: source, steps: [{ op: 'verse.compose', args: {
    blocks: [{ kind: 'paragraph', text: '原文ABC', formatProfile: { rPr: '<w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Arial"/><w:sz w:val="24"/></w:rPr>', pPr: '<w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>' } }],
  } }], after });
  const extract = () => runLocal(source, 'read', { op: 'verse.extractStyleProfile',
    args: { profilePath, templatePath, samples: { body: { text: '原文ABC' } } } });
  const { version } = await extract();
  const compile = () => runLocal(null, 'read', { op: 'verse.profileToRules',
    args: { profilePath, rulesPath, targets: { body: { text: '新稿ABC' } } } });
  await compile();
  const compiled = await readJson(rulesPath);
  assert.equal(compiled.sourceSha256, version);
  assert.equal(compiled.rules[0].args.properties.fontSizePt, 12);
  await assert.rejects(compile(), { code: 'EEXIST' });
  const blank = await runFile(templatePath, 'read', { op: 'verse.overview' });
  assert.equal(blank.result.counts.characters, 0);
  const saved = await runLocal(templatePath, 'edit', {
    version: blank.version, profilePath, output, steps: [
      { op: 'create.heading', args: { text: '第一章', level: 1, formatProfile: 'body' } },
      { op: 'create.paragraph', args: { text: '新稿ABC', formatProfile: 'body' } },
      { op: 'create.table', args: { rows: 1, columns: 2, formatProfile: 'body' } },
      { op: 'tables.setCellText', args: { rowIndex: 0, columnIndex: 1, text: '数据' }, bind: { nodeId: '2.table.nodeId' } },
    ], after: [{ op: 'verse.acceptance', args: { rulesPath }, path: 'ok', expect: true }],
  });
  assert.equal(saved.status, 'saved');
  assert.equal((await readdir(dir)).length, 5);

  const args = { rules: [{ id: 'size', kind: 'typography', args: { text: '新稿ABC', properties: { fontSizePt: 14, ascii: 'Arial', eastAsia: '黑体' } } }] };
  const checked = await runFile(output, 'read', { op: 'verse.acceptance', args });
  assert.equal(checked.result.failed, 1);
  const step = checked.result.results[0].evidence.rows[0].suggestedFix;
  assert.equal(step.op, 'format.apply');
  assert.deepEqual(step.args.inline, { rFonts: { eastAsia: '黑体' }, fontSize: 14 });
  const fixed = await runFile(output, 'edit', {
    version: checked.version, steps: [step], after: [{ op: 'verse.acceptance', args, path: 'ok', expect: true }],
  });
  assert.equal(fixed.status, 'preview');
});

test('local images and DOCX paths are expanded only by the local adapter', async (t) => {
  const projected = await runLocal(null, 'catalog', { op: 'create.image', path: 'mode' });
  assert.equal(projected.result, 'write');
  const dir = await directory(t);
  const picture = join(dir, '图片.png');
  const source = join(dir, '源.docx');
  await writeFile(picture, Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aFYsAAAAASUVORK5CYII=', 'base64'));
  const image = () => ({ version: 'new', output: source, steps: [{ op: 'create.image', args: { src: picture, alt: 'dot' } }],
    after: [{ op: 'verse.overview', path: 'counts.images', expect: 1 }] });
  await assert.rejects(runFile(null, 'edit', image()), { code: 'INLINE_ONLY' });
  assert.equal((await runLocal(null, 'edit', image())).status, 'saved');
  const template = () => ({ version: 'new', output: join(dir, 'template.docx'),
    steps: [{ op: 'templates.apply', args: { source } }],
    after: [{ op: 'verse.overview', path: 'counts.images', expect: 0 }] });
  await assert.rejects(runFile(null, 'edit', template()), { code: 'INLINE_ONLY' });
  assert.equal((await runLocal(null, 'edit', template())).status, 'saved');
});

test('the mixed example supports a superscript next to inline math and bibliography text', async (t) => {
  const plan = await readJson(new URL('../examples/compose.json', import.meta.url));
  const blocks = plan.steps[0].args.blocks;
  blocks[1].runs.push({ text: '见[1]。' });
  plan.output = join(await directory(t), 'mixed.docx');
  const result = await runFile(null, 'edit', plan);
  assert.equal(result.status, 'saved');
  const checked = await runFile(plan.output, 'read', { op: 'verse.acceptance', args: plan.after[0].args });
  assert.equal(checked.result.passed, 3);
  assert.equal(checked.result.results.at(-1).evidence.superscript.length, 2);
});
