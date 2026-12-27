import test from 'node:test';
import assert from 'node:assert/strict';
import { tmpdir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { copyFile, mkdtemp, rm, readdir } from 'node:fs/promises';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

test('stdio MCP exposes four tools, previews without a file and reads a verified result', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'verse-mcp-'));
  const file = join(folder, 'source.docx');
  const cli = fileURLToPath(new URL('../cli.mjs', import.meta.url));
  const client = new Client({ name: 'test-docx', version: '1.0' });
  try {
    await copyFile(
      new URL('../../docs/public/fixtures/word-compatibility/1-01-bold-italic.docx', import.meta.url),
      file,
    );
    await client.connect(new StdioClientTransport({ command: process.execPath, args: [cli, 'mcp', file] }));
    const { tools } = await client.listTools();
    assert.deepEqual(
      tools.map((t) => t.name),
      ['docx_catalog', 'docx_read', 'docx_audit', 'docx_edit'],
    );
    const invoke = async (name, args, isError = false) => {
      const r = await client.callTool({ name: 'docx_' + name, arguments: args });
      assert.equal(!!r.isError, isError, r.content[0].text);
      return JSON.parse(r.content[0].text);
    };
    const { version, result } = await invoke('read', { op: 'verse.find', args: { text: 'Bold and italic' } });
    assert.equal(result.total, 1);
    const query = { op: 'verse.find', args: { text: 'Bold and italic' }, path: 'items.0.anchor.text' };
    const first = (await invoke('read', { ...query, chunk: { version, offset: 0, length: 6 } })).result;
    const last = (await invoke('read', { ...query, chunk: { version, offset: first.nextOffset, digest: first.digest } })).result;
    assert.equal(JSON.parse(first.text + last.text), 'Bold and italic');
    await invoke('read', { ...query, chunk: { version, offset: 6, digest: 'stale' } }, true);
    const args = {
      version,
      steps: [{ op: 'replace', anchor: result.items[0].anchor, args: { text: 'Updated heading' } }],
      after: [{ op: 'verse.find', args: { text: 'Updated heading' }, path: 'total', expect: 1 }],
    };
    assert.equal((await invoke('edit', args)).status, 'preview');
    assert.deepEqual(await readdir(folder), ['source.docx']);
    assert.equal((await invoke('edit', { ...args, output: '../other.docx' }, true)).code, 'INVALID_PATH');
    const saved = await invoke('edit', { ...args, output: 'accepted.docx' });
    assert.equal(saved.status, 'saved');
    assert.equal((await invoke('audit', { from: saved.output, checks: args.after })).result.ok, true);
    assert.equal((await invoke('catalog', { op: 'verse.insertEquation' })).result.mode, 'write');
    const profile = { op: 'verse.submissionCheck', args: {
      school: '示例', program: '示例', stage: '终稿', stages: [{ stage: '终稿', requiredRules: ['eq'] }],
      sources: [{ source: '示例', edition: '1', clause: '1', stages: ['终稿'], rules: [
        { id: 'eq', kind: 'equations', args: { min: 1, requireNumbered: true } },
      ] }],
    } };
    const formula = { from: saved.output, version: saved.version, output: 'formula.docx',
      steps: [{ op: 'verse.insertEquation', args: { latex: 'a^2' } }], after: [{ ...profile, path: 'ok', expect: true }] };
    assert.equal((await invoke('edit', formula, true)).code, 'REOPEN_FAILED');
    assert.ok(!(await readdir(folder)).includes(formula.output));
    formula.steps[0].args.number = '1';
    const numbered = await invoke('edit', formula);
    assert.equal((await invoke('read', { from: numbered.output, ...profile })).result.ok, true);
    assert.equal((await invoke('edit', formula, true)).code, 'EEXIST');
    assert.equal((await invoke('read', { from: 'unknown.docx', op: 'info' }, true)).code, 'UNKNOWN_SOURCE');
  } finally {
    await client.close();
    await rm(folder, { recursive: true, force: true, maxRetries: 3 });
  }
});
