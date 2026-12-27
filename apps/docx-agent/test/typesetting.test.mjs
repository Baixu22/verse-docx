import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { resolve, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { runFile } from '../src/index.mjs';
import { fingerprint } from '../src/render-scope.mjs';
import { checkEquations, checkRunning, checkTypography } from '../src/typesetting.mjs';
import xml from 'xml-js';

const type = (properties) => ({ id: 'fonts', kind: 'typography', args: { text: '混排 XYZ', properties } });
const stories = (...items) => ({ id: 'story', kind: 'runningStories', args: { items } });
const story = { sectionIndex: 1, area: 'header', variant: 'even' };
const props = { eastAsia: '宋体', ascii: 'Arial', lineRule: 'exact', line: 360, firstLine: 480 };
const pkg = { missing: [], parts: new Map([['word/document.xml', xml.xml2js(
  '<document><body><p><pPr><pStyle val="b"/></pPr><r><t>混排 XYZ</t></r></p><sectPr/></body></document>').elements[0]],
  ['word/styles.xml', xml.xml2js('<styles><style styleId="a"><rPr><rFonts eastAsia="宋体" ascii="Arial"/></rPr></style><style styleId="b"><basedOn val="a"/><pPr><spacing lineRule="exact" line="360"/><ind firstLine="480"/></pPr></style></styles>').elements[0]]]) };

test('inherited Latin and CJK faces, spacing mode, indent and missing story evidence are distinct', () => {
  assert.equal(checkTypography(type(props), pkg).status, 'passed');
  for (const patch of [{ eastAsia: 'Arial' }, { ascii: '宋体' }, { lineRule: 'auto' }, { firstLine: 24 }])
    assert.equal(checkTypography(type(patch), pkg).status, 'failed');
  assert.equal(checkTypography(type({ firstLineChars: 200 }), pkg).status, 'unknown');
  assert.equal(checkRunning(stories({ ...story, linked: true }), pkg).status, 'unknown');
});

test('character style inheritance reads run properties without replacing paragraph layout', () => {
  const characterStyle = { ...pkg, parts: new Map(pkg.parts) };
  characterStyle.parts.set('word/document.xml', xml.xml2js(
    '<document><body><p><pPr><pStyle val="b"/></pPr><r><rPr><rStyle val="c"/></rPr><t>混排 XYZ</t></r></p></body></document>').elements[0]);
  characterStyle.parts.set('word/styles.xml', xml.xml2js(
    '<styles><style styleId="a"><rPr><rFonts eastAsia="宋体" ascii="Arial"/></rPr></style><style styleId="b"><basedOn val="a"/><pPr><spacing lineRule="exact" line="360"/><ind firstLine="480"/></pPr></style><style styleId="c" type="character"><pPr><spacing lineRule="auto" line="240"/><ind left="120"/></pPr><rPr><rFonts eastAsia="宋体" ascii="Arial"/></rPr></style></styles>').elements[0]);
  assert.equal(checkTypography(type(props), characterStyle).status, 'passed');
});

test('a declared story with a missing relationship or missing part remains unknown', () => {
  const sectionPackage = (rels, parts = []) => ({
    missing: [],
    parts: new Map([
      ['word/document.xml', xml.xml2js('<document><body><sectPr><headerReference type="default" id="h1"/></sectPr></body></document>').elements[0]],
      ['word/_rels/document.xml.rels', xml.xml2js('<Relationships>' + rels + '</Relationships>').elements[0]],
      ...parts.map(([path, source]) => [path, xml.xml2js(source).elements[0]]),
    ]),
  });
  const rule = stories({ sectionIndex: 0, area: 'header', variant: 'default', active: true });
  const absentRelation = sectionPackage('');
  const absentPart = sectionPackage('<Relationship Id="h1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>');
  const relationshipResult = checkRunning(rule, absentRelation);
  const partResult = checkRunning(rule, absentPart);
  assert.equal(relationshipResult.status, 'unknown');
  assert.deepEqual(relationshipResult.evidence.rows[0].missing, ['relationship']);
  assert.equal(partResult.status, 'unknown');
  assert.deepEqual(partResult.evidence.rows[0].missing, ['part']);
});

test('OMML equations require an adjacent number and preserve the requested alignment', () => {
  const mathPkg = {
    missing: [],
    parts: new Map([['word/document.xml', xml.xml2js(
      '<document><body><p><pPr><jc val="center"/></pPr><oMathPara><oMath><r><t>x</t></r></oMath></oMathPara></p><p><r><t>（3-1）</t></r></p></body></document>').elements[0]]]),
  };
  const equationRule = { id: 'equation', kind: 'equations', severity: 'error',
    args: { min: 1, max: 1, requireNumbered: true, alignment: 'center' } };
  assert.equal(checkEquations(equationRule, mathPkg).status, 'passed', JSON.stringify(checkEquations(equationRule, mathPkg)));
  const unnumbered = { ...mathPkg, parts: new Map([['word/document.xml', xml.xml2js(
    '<document><body><p><pPr><jc val="left"/></pPr><oMath><r><t>x</t></r></oMath></p><p><r><t>ordinary text</t></r></p></body></document>').elements[0]]]) };
  const result = checkEquations(equationRule, unnumbered);
  assert.equal(result.status, 'failed');
  assert.deepEqual(result.evidence.rows[0].different, ['number', 'alignment']);
  const interveningEquation = { ...mathPkg, parts: new Map([['word/document.xml', xml.xml2js(
    '<document><body><p><oMath><r><t>x</t></r></oMath></p><p><oMath><r><t>y</t></r></oMath></p><p><r><t>(3-1)</t></r></p></body></document>').elements[0]]]) };
  assert.equal(checkEquations(equationRule, interveningEquation).status, 'failed');
});

test('advanced thesis fixture exposes continuation labels, repeated headers and numbered OMML equations', { skip: !process.env.VERSE_TEST_WORD }, async () => {
  const file = fileURLToPath(new URL('../../../.cache/verse-docx-fixtures/advanced.docx', import.meta.url));
  const continuation = (number) => ({ id: 'continued', kind: 'captions', args: {
    exact: false, items: [{ prefix: '续表', start: number, end: number, contiguous: true }],
  } });
  const rules = [
    { id: 'header', kind: 'tableStructure', args: { items: [{ tableOrdinal: 0, repeatHeaderRows: [0] }] } },
    continuation(1),
    { id: 'equation', kind: 'equations', args: { min: 1, max: 1, requireNumbered: true, alignment: 'center' } },
  ];
  const { result } = await runFile(file, 'read', { op: 'verse.acceptance', args: { rules } });
  assert.deepEqual(result.results.map((item) => item.status), ['passed', 'passed', 'passed'], JSON.stringify(result));
  const wrong = await runFile(file, 'read', { op: 'verse.acceptance', args: { rules: [
    { id: 'header', kind: 'tableStructure', args: { items: [{ tableOrdinal: 0, repeatHeaderRows: [1] }] } },
    continuation(2),
  ] } });
  assert.deepEqual(wrong.result.results.map((item) => item.status), ['failed', 'failed'], JSON.stringify(wrong.result));
});

test('equation postconditions observe the revised label after saving', { skip: !process.env.VERSE_TEST_WORD }, async (t) => {
  const file = fileURLToPath(new URL('../../../.cache/verse-docx-fixtures/advanced.docx', import.meta.url));
  const dir = await mkdtemp(join(tmpdir(), 'equation-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const { version, result } = await runFile(file, 'read', { op: 'verse.find', args: { text: '（3-1）' } });
  const number = (numberPattern) => ({ op: 'verse.acceptance', path: 'ok', expect: true, args: { rules: [
    { id: 'number', kind: 'equations', args: { min: 1, requireNumbered: true, numberPattern } },
  ] } });
  const output = join(dir, 'updated.docx');
  const saved = await runFile(file, 'edit', {
    version, output, before: [number('（3-1）')],
    steps: [{ op: 'replace', anchor: result.items[0].anchor, args: { text: '（3-2）' } }],
    after: [number('（3-2）')],
  });
  assert.equal(saved.checks.ok, true);
  assert.equal(await fingerprint(file), version);
  assert.equal((await runFile(output, 'audit', { checks: [number('（3-1）')] })).result.failed, 1);
});

async function protect(t, file, text, rules) {
  const dir = await mkdtemp(join(tmpdir(), 'protect-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const output = join(dir, 'changed.docx');
  const query = { op: 'verse.acceptance', args: { rules } };
  const { version, result } = await runFile(file, 'read', query);
  assert.ok(result.ok, JSON.stringify(result));
  const { result: plan } = await runFile(file, 'read', { op: 'verse.find', args: { text, limit: 1 } });
  const saved = await runFile(file, 'edit', { version, steps: [{ op: 'replace', anchor: plan.items[0].anchor, args: { text: text + '核验' } }], output, after: [
    { op: 'verse.find', args: { text: text + '核验' }, path: 'total', expect: 1 },
    { ...query, path: 'ok', expect: true },
  ] });
  assert.equal(await fingerprint(file), version);
  assert.equal(await fingerprint(output), saved.version);
  assert.notEqual(version, saved.version);
}

test('saved synthetic mixed styles and first/even/linked stories survive an unrelated edit', { skip: !process.env.VERSE_TEST_WORD }, async (t) => {
  const file = fileURLToPath(new URL('../../../.cache/verse-docx-fixtures/mixed.docx', import.meta.url));
  const first = { ...story, variant: 'first', area: 'footer', text: '独立', linked: false, active: true };
  const even = { ...story, linked: true, text: '偶数', active: true, restart: true, start: 1, format: 'upperRoman' };
  const wrong = [{ ...first, active: false }, { ...even, linked: false }, { ...even, active: false }, { ...even, restart: false }, { ...even, linkMode: 'own' }];
  const { result } = await runFile(file, 'read', { op: 'verse.acceptance', args: { rules: wrong.map((item, i) => ({ ...stories(item), id: String(i) })) } });
  assert.equal(result.failed, 5, JSON.stringify(result));
  await protect(t, file, '独立修改', [stories({ ...even, linkMode: 'linked' }, { ...first, linkMode: 'own' }), type(props)]);
});
for (const name of ['computing', 'management']) test('protect real template: ' + name, { skip: !process.env.VERSE_TEMPLATE_DIR }, async (t) => {
  const computing = name === 'computing';
  const rules = [stories(...[0, 1, 2].map((sectionIndex) => ({ sectionIndex, variant: 'default', area: 'header',
    linked: computing ? sectionIndex === 2 : sectionIndex > 0, first: computing || sectionIndex === 0,
    headerTwips: computing || sectionIndex === 0 ? 1134 : 851, footerTwips: computing || sectionIndex === 0 ? 567 : 992,
    gutterTwips: computing || sectionIndex === 0 ? 567 : 0, restart: computing || sectionIndex > 0,
  })))];
  await protect(t, resolve(process.env.VERSE_TEMPLATE_DIR, 'hdu-' + name + '.docx'), '参考文献', rules);
});
