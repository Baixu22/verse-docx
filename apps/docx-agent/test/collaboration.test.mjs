import test from 'node:test';
import assert from 'node:assert/strict';
import { setTimeout as delay } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { Hocuspocus } from '@hocuspocus/server';
import { SuperDocClient } from '@superdoc/sdk';
import { bindDocument } from '../src/index.mjs';

test(
  'a live agent sees peer edits, refuses a stale version and publishes its own checked change',
  { timeout: 30000 },
  async () => {
    const server = new Hocuspocus({ address: '127.0.0.1', port: 0, quiet: true });
    const client = new SuperDocClient({ startupTimeoutMs: 30000 });
    await server.listen();
    try {
      await client.connect();
      const seed = fileURLToPath(
        new URL('../../docs/public/fixtures/word-compatibility/1-01-bold-italic.docx', import.meta.url),
      );
      const room = {
        providerType: 'hocuspocus',
        url: 'ws://127.0.0.1:' + server.address.port,
        documentId: 'agent-check',
      };
      const doc = await client.open({ doc: seed, collaboration: { ...room, roomMode: 'create' } });
      const peer = await client.open({ collaboration: { ...room, roomMode: 'join' } });
      const run = await bindDocument(client, doc);
      const { version } = await run('read', { op: 'verse.overview' });
      await peer.create.paragraph({ text: 'Shared test marker' });
      const waitFor = async (handle, needle) => {
        for (let i = 0; i < 60; i++) {
          if ((await handle.getText({})).includes(needle)) return;
          await delay(50);
        }
        assert.fail('Missing peer text ' + needle);
      };
      await waitFor(doc, 'Shared test marker');
      const plan = {
        version,
        steps: [{ op: 'replace', anchor: { text: 'Shared test marker' }, args: { text: 'Verified change' } }],
        after: [{ op: 'verse.find', args: { text: 'Verified change' }, path: 'total', expect: 1 }],
      };
      await assert.rejects(run('edit', plan), { code: 'STALE_REVISION' });
      const now = await run('read', { op: 'verse.find', args: { text: 'Shared test marker' } });
      const response = await run('edit', { ...plan, version: now.version });
      assert.equal(response.checks.ok, true);
      await waitFor(peer, 'Verified change');

      await peer.create.paragraph({ text: '甲X乙X丙' });
      await waitFor(doc, '甲X乙X丙');
      const lookup = await run('read', { op: 'verse.find', args: { text: '甲X' } });
      const first = lookup.result.items[0].anchor;
      const hits = await run('read', { op: 'verse.find', args: { text: 'X', blockId: first.blockId } });
      const edit = (anchor, text) => ({ op: 'replace', anchor, args: { text } });
      const expand = edit(first, '甲X甲X');
      const revise = {
        version: hits.version,
        steps: [expand, edit(hits.result.items[1].anchor, 'Y')],
        after: [{ op: 'verse.find', args: { text: '甲X甲X乙Y丙' }, path: 'total', expect: 1 }],
      };
      await assert.rejects(run('edit', { ...revise, steps: [expand, edit(hits.result.items[0].anchor, 'Y')] }),
        (e) => e.code === 'OVERLAPPING_TARGET' && e.details.applied.length === 0);
      await run('edit', revise);
      await waitFor(peer, '甲X甲X乙Y丙');

      const fresh = await run('read', { op: 'verse.find', args: { text: '乙Y丙' } });
      const failing = { ...revise, version: fresh.version, steps: [edit(fresh.result.items[0].anchor, '乙YY丙')] };
      await assert.rejects(run('edit', failing), (e) =>
        e.code === 'POSTCONDITION_FAILED' && e.details.applied.length === 1 &&
        e.details.lastVerifiedRevision !== failing.version);
      await waitFor(peer, '甲X甲X乙YY丙');
      await assert.rejects(run('edit', failing), { code: 'STALE_REVISION' });
      assert.equal((await run('read', { op: 'verse.find', args: { text: '甲X甲X乙YY丙' } })).result.total, 1);
      await peer.close({ discard: true });
      await doc.close({ discard: true });
    } finally {
      await client.dispose();
      await server.destroy();
    }
  },
);

test('live list conversion requires reviewed sequence scope and preserves the other peer sequence', async () => {
  const server = new Hocuspocus({ address: '127.0.0.1', port: 0, quiet: true });
  const client = new SuperDocClient({ startupTimeoutMs: 30000 });
  await server.listen();
  try {
    await client.connect();
    const room = { providerType: 'hocuspocus', url: 'ws://127.0.0.1:' + server.address.port, documentId: 'impact' };
    const seed = fileURLToPath(new URL('../../docs/public/fixtures/word-compatibility/5-06-multilevel-lists.docx', import.meta.url));
    const doc = await client.open({ doc: seed, collaboration: { ...room, roomMode: 'create' } });
    const peer = await client.open({ collaboration: { ...room, roomMode: 'join' } });
    const run = await bindDocument(client, doc);
    const before = (await peer.lists.list({ limit: 100 })).items;
    const { version, result } = await run('read', { op: 'verse.listRepairPlan',
      args: { text: 'Level 2 again', patch: { level: 0, kind: 'bullet' } } });
    assert.equal(result.impact.lists.affected, 12);
    const request = { version, steps: result.steps,
      after: [{ op: 'verse.lists', args: { kind: 'bullet' }, path: 'total', expect: 12 }] };
    await assert.rejects(run('edit', request), { code: 'IMPACT_CONFIRMATION_REQUIRED' });
    assert.deepEqual((await peer.lists.list({ limit: 100 })).items, before);
    const response = await run('edit', { ...request, confirmImpact: result.impact.confirmation });
    assert.equal(response.impact.lists.changed, 12);
    for (let i = 0; i < 60; i++) {
      const items = (await peer.lists.list({ limit: 100 })).items;
      if (items.slice(0, 12).every((row) => row.kind === 'bullet') && items[9].level === 0) {
        assert.deepEqual(items.slice(12), before.slice(12));
        return;
      }
      await delay(50);
    }
    assert.fail('Peer did not receive the reviewed conversion.');
  } finally {
    await client.dispose();
    await server.destroy();
  }
});
