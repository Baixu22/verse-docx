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
      await peer.close({ discard: true });
      await doc.close({ discard: true });
    } finally {
      await client.dispose();
      await server.destroy();
    }
  },
);
