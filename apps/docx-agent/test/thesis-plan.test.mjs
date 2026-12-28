import assert from 'node:assert/strict';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { Hocuspocus } from '@hocuspocus/server';
import { SuperDocClient } from '@superdoc/sdk';
import { bindDocument, compileThesisPlan, runFile } from '../src/index.mjs';

const request = JSON.parse(await readFile(new URL('../examples/thesis-plan.json', import.meta.url), 'utf8'));
const simple = {
  title: 'Synthetic thesis', abstracts: [{ heading: 'Abstract', text: 'Synthetic text.', keywordsLabel: 'Keywords:',
    keywords: ['plan'], separator: ';' }], sections: [{ heading: 'Method', blocks: [{ kind: 'paragraph', text: 'Methodology.' }] }],
};
const editRequest = ({ before, steps, after, savedAfter }, version, output) => ({
  version, before, steps, after: [...after, ...savedAfter], ...(output && { output }),
});

test('thesis validation identifies missing, placeholder, malformed and skipped content', () => {
  const issues = (args) => {
    try { compileThesisPlan(args); } catch (error) { return error.issues; }
    assert.fail('Expected invalid plan');
  };
  const blocks = (...blocks) => [{ ...simple.sections[0], blocks }];
  const cases = [
    [{ title: ' ' }, ['title']],
    [{ abstracts: [] }, ['abstracts']],
    [{ sections: [{ ...simple.sections[0], level: 2 }] }, ['sections', 0, 'level']],
    [{ sections: [...simple.sections, { ...simple.sections[0], level: 3 }] }, ['sections', 1, 'level']],
    [{ sections: blocks({ kind: 'paragraph', text: 'Ready? {{replace me}}' }) }, ['sections', 0, 'blocks', 0, 'text']],
    [{ sections: blocks({ kind: 'paragraph', runs: [{ text: '{{wait' }, { text: '}}', bold: true }] }) },
      ['sections', 0, 'blocks', 0, 'runs']],
    [{ sections: blocks({ kind: 'paragraph', text: 'One\nTwo' }) }, ['sections', 0, 'blocks', 0, 'text']],
    [{ sections: blocks({ kind: 'table', caption: 'Table 1', cells: [['A', 'B'], ['C']] }) }, ['sections', 0, 'blocks', 0, 'cells', 1]],
    [{ sections: blocks({ kind: 'figure', caption: 'Figure 1', alt: 'Graphic', src: 'file:///graphic.png' }) }, ['sections', 0, 'blocks', 0, 'src']],
    [{ sections: blocks({ kind: 'equation', args: { latex: 'x', inline: { blockId: 'old', offset: 0 } } }) }, ['sections', 0, 'blocks', 0, 'args']],
    [{ references: { heading: 'References', entries: [] } }, ['references', 'entries']],
  ];
  for (const [patch, path] of cases) assert.deepEqual(issues({ ...simple, ...patch })[0].path, path);
  const large = compileThesisPlan({ ...simple, sections: blocks(...Array.from({ length: 300 }, () => ({ kind: 'paragraph', text: 'More' }))) });
  assert.equal(large.steps.length, 1);
  assert.equal(large.steps[0].op, 'verse.compose');
  assert.equal(large.steps[0].args.blocks.length, 305);
});

test('plans bind to this batch’s own tables and TOC and distinguish saved-file checks', () => {
  const input = structuredClone(request.args);
  input.sections[2].blocks.push({ ...input.sections[2].blocks[0], caption: '表2-2 重复样本', repeatHeader: false });
  const plan = compileThesisPlan(input);
  const tableIndices = plan.steps.flatMap(({ op }, i) => op === 'create.table' ? [i] : []);
  assert.equal(tableIndices.length, 2);
  const tables = plan.steps.filter(({ op }) => op === 'tables.setCellText');
  assert.deepEqual(tables.map(({ bind }) => bind.nodeId), tableIndices.flatMap((i) => Array(6).fill(i + '.table.nodeId')));
  const first = plan.steps.findIndex(({ args }) => args.text === input.sections[0].heading);
  assert.deepEqual(plan.steps.at(-1), { op: 'verse.insertToc', args: { depth: input.toc.depth }, bind: { beforeHeading: first + '.heading.nodeId' } });
  assert.deepEqual(plan.savedAfter[0].args.rules.map(({ kind }) => kind), ['tableStructure', 'equations']);
  assert.equal(JSON.stringify(plan.after).includes('repeatHeaderRows'), false);
  assert.deepEqual(compileThesisPlan(simple).savedAfter, []);
});

test('discovered plan previews and saves from blank, and refuses a nonblank source or failed reopen without publishing', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'verse-thesis-'));
  t.after(() => rm(dir, { recursive: true, force: true, maxRetries: 3 }));
  const output = join(dir, 'thesis.docx');
  const { result: spec } = await runFile(null, 'catalog', { op: request.op, param: 'sections' });
  assert.equal(spec.mode, 'read');
  assert.equal(spec.parameters.type, 'array');
  const { result: plan, version } = await runFile(null, 'read', request);
  assert.equal(version, 'new');
  assert.deepEqual(plan, compileThesisPlan(request.args));
  const preview = await runFile(null, 'edit', editRequest(plan, version));
  assert.equal(preview.status, 'preview');
  assert.equal(preview.checks.passed, 5);
  assert.deepEqual(await readdir(dir), []);
  const saved = await runFile(null, 'edit', editRequest(plan, version, output));
  assert.equal(saved.status, 'saved');
  assert.equal(saved.applied.length, plan.steps.length);
  assert.equal(saved.checks.passed, preview.checks.passed);
  const { result: reopened } = await runFile(output, 'audit', { checks: [...plan.after, ...plan.savedAfter] });
  assert.equal(reopened.ok, true);
  const marker = join(dir, 'forbidden.docx');
  await assert.rejects(runFile(output, 'edit', editRequest(plan, saved.version, marker)), { code: 'PRECONDITION_FAILED' });
  const broken = structuredClone(plan);
  broken.steps.splice(broken.steps.findIndex(({ op }) => op === 'verse.insertEquation'), 1,
    { op: 'create.paragraph', args: { text: 'N=n1+n2（1-1）' } });
  await assert.rejects(runFile(null, 'edit', editRequest(broken, version, marker)), { code: 'REOPEN_FAILED' });
  assert.deepEqual(await readdir(dir), ['thesis.docx']);
});

test('a blank live room can apply the structural plan and share it with its peer', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'verse-thesis-live-'));
  const server = new Hocuspocus({ address: '127.0.0.1', port: 0, quiet: true });
  const client = new SuperDocClient({ stateDir: dir, startupTimeoutMs: 30000 });
  t.after(async () => {
    await client.dispose();
    await server.destroy();
    await rm(dir, { recursive: true, force: true, maxRetries: 3 });
  });
  await server.listen();
  await client.connect();
  const collaboration = { providerType: 'hocuspocus', url: 'ws://127.0.0.1:' + server.address.port, documentId: 'thesis' };
  const doc = await client.open({ collaboration: { ...collaboration, roomMode: 'create' } });
  const peer = await client.open({ collaboration: { ...collaboration, roomMode: 'join' } });
  const run = await bindDocument(client, doc);
  const { version, result: { before, steps, after, savedAfter } } = await run('read', request);
  assert.equal((await run('edit', { version, before, steps, after })).checks.ok, true);
  for (let i = 0; i < 60; i++) {
    const text = await peer.getText({});
    const toc = (await peer.toc.list({})).items[0];
    if (text.includes(request.args.title) && text.includes('感谢示例审阅人。') && toc?.entryCount === 9) {
      assert.equal(toc.sourceConfig.outlineLevels.to, request.args.toc.depth);
      assert.equal(toc.displayConfig.hyperlinks, true);
      const output = join(dir, 'peer.docx');
      assert.equal((await peer.save({ out: output })).saved, true);
      await peer.close({ discard: true });
      await doc.close({ discard: true });
      const { version: snapshot, result } = await runFile(output, 'audit', { checks: [...after, ...savedAfter] });
      assert.ok(result.ok, JSON.stringify(result));
      if (process.env.VERSE_TEST_WORD) {
        const { result: plan } = await runFile(output, 'read', { op: 'verse.tocRepairPlan', args: { mode: 'all' } });
        const profile = JSON.parse(await readFile(new URL('../examples/submission.json', import.meta.url), 'utf8'));
        const file = await runFile(output, 'edit', { version: snapshot, steps: plan.steps, output: join(dir, 'final.docx'),
          finalize: { tocPageNumbers: true }, after: [...after, ...savedAfter, { ...profile, path: 'automatedOk', expect: true }] });
        assert.equal(file.finalization.tocPageNumbers.entryCount, 9);
      }
      return;
    }
    await delay(50);
  }
  assert.fail('The peer did not receive the draft.');
});
