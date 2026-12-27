import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { compileProfile, verifyProfile } from '../src/index.mjs';
import { checkAbstract } from '../src/profile.mjs';
import { checkToc } from '../src/target-checks.mjs';
const example = async (name) => JSON.parse(await readFile(new URL('../../../examples/thesis/school-' + name + '.profile.json', import.meta.url)));
const blocks = (n, separator) => ['摘要', '甲'.repeat(n), '关键词：' + ['甲', '乙', '丙'].join(separator)].map((text) => ({ type: 'paragraph', text }));

test('opposite abstract, keywords, cover and TOC requirements activate by school and delivery stage', async () => {
  for (const name of ['a', 'b']) {
    const p = await example(name);
    const [abstract, toc, identity] = compileProfile(p).rules;
    const blind = name === 'a';
    for (const [n, sep, ok] of [[100, '；', blind], [400, '；', blind], [400, '，', !blind], [800, '，', !blind]])
      assert.equal(checkAbstract(abstract, blocks(n, sep)).ok, ok);
    assert.equal(checkAbstract(abstract, [...blocks(100, '；'), ...blocks(100, '；')]).status, 'unknown');
    assert.equal(checkToc(toc, { tablesOfContents: [] }).ok, blind);
    assert.equal(identity.kind, blind ? 'requiredText' : 'tableLabels');
    assert.notEqual(compileProfile({ ...p, stage: blind ? '署名' : '盲审' }).rules[2].kind, identity.kind);
  }
});

test('a warning stays advisory; an unresolved template conflict blocks release with both sources', async () => {
  const p = await example('a');
  const run = async (_, { args }) => ({ version: 'v', result: { results: args.rules.map((r) => ({ ...r, status: r.severity === 'error' ? 'passed' : 'failed' })) } });
  const clean = await verifyProfile(run, p);
  assert.equal(clean.ok, true);
  assert.equal(clean.advisory[0].status, 'failed');
  for (const [source, gutter] of [['书面规范', 1 / 2.54], ['专业模板', 0]]) p.sources.push({ ...p.sources[0], source,
    rules: [{ id: 'binding', kind: 'sectionGeometry', args: { margins: [{ sectionIndex: 1, gutter }] } }] });
  const disputed = await verifyProfile(run, p);
  assert.equal(disputed.ok, false);
  assert.deepEqual(disputed.conflicts[0].choices.map((c) => c.origin.source), ['书面规范', '专业模板']);
  assert.equal((await verifyProfile(run, { ...p, stage: 'other' })).ok, false);
});
