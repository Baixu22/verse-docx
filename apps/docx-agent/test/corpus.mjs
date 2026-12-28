import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readdir, readFile, mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { SuperDocClient } from '@superdoc/sdk';
import { bindDocument } from '../src/index.mjs';

const root = fileURLToPath(new URL('../../docs/public/fixtures/word-compatibility/', import.meta.url));
const files = (await readdir(root)).filter((f) => f.endsWith('.docx'));
const summary = {
  documents: 0,
  runs: 0,
  references: 0,
  tables: 0,
  cells: 0,
  complexCells: 0,
  unresolved: 0,
  missingRuns: 0,
  recoveredSelections: 0,
  splitSelections: 0,
  diagnostics: {},
};
assert.ok(files.length > 0, 'No DOCX found');
const digest = async (file) =>
  createHash('sha256')
    .update(await readFile(file))
    .digest('hex');
const stateDir = await mkdtemp(join(tmpdir(), 'docx-corpus-'));
try {
  for (let i = 0; i < files.length; i += 10) {
    const client = new SuperDocClient({ stateDir, startupTimeoutMs: 30000 });
    try {
      await client.connect();
      for (const name of files.slice(i, i + 10)) {
        const file = join(root, name);
        const hash = await digest(file);
        const doc = await client.open({ doc: file });
        try {
          const run = await bindDocument(client, doc);
          const read = async (op, args = {}) => (await run('read', { op, args })).result;
          if (!summary.catalog) {
            const {
              result: { groups, total },
            } = await run('catalog');
            let readOps = 0,
              writeOps = 0;
            for (const [op, cap] of Object.entries((await doc.capabilities.get({})).operations)) {
              if (!cap.available) continue;
              const { result } = await run('catalog', { op });
              assert.equal(result.parameters.type, 'object', op);
              assert.ok(result.parameters.properties, op);
              if (result.mode === 'write') writeOps++;
              else readOps++;
            }
            const extensions = ['tables.setCellContent', 'tables.applyThreeLine', 'blocks.deleteSection', 'blocks.copySection', 'sections.splitDocument'];
            for (const op of extensions) assert.equal((await run('catalog', { op })).result.op, op);
            assert.equal(readOps + writeOps + groups.verse.read + groups.verse.write + extensions.length, total);
            summary.catalog = { readOps, writeOps, views: groups.verse.read, extensionWrites: groups.verse.write };
          }
          await read('verse.overview');
          const profile = await read('verse.profile');
          summary.runs += profile.runs;
          summary.missingRuns += profile.missing;
          summary.recoveredSelections += profile.recoveredSelections;
          summary.splitSelections += profile.splitSelections;
          for (const key of profile.diagnostics) summary.diagnostics[key] = (summary.diagnostics[key] ?? 0) + 1;
          if (profile.unresolvedPages) {
            assert.ok(profile.gaps.length);
            summary.unresolved++;
          }
          summary.references += (await read('verse.references')).total;
          const { blocks } = await read('blocks.list', { nodeTypes: ['table'] });
          for (const { nodeId } of blocks) {
            let offset = 0;
            let count = 0;
            do {
              const p = await read('verse.table', { nodeId, offset, limit: 100 });
              count += p.items.length;
              summary.cells += p.items.length;
              summary.complexCells += p.items.filter((c) => c.text === undefined).length;
              offset = p.next;
            } while (offset);
            if (count > 100) {
              const { result } = await run('audit', {
                details: true,
                checks: [{ op: 'verse.table', args: { nodeId }, path: 'items.*.column', compare: 'every', expect: -1 }],
              });
              assert.equal(result.results[0].mismatches, count);
            }
            summary.tables++;
          }
          summary.documents++;
        } catch (error) {
          console.error(name, error.message);
          process.exitCode = 1;
        } finally {
          await doc.close({ discard: true });
        }
        if ((await digest(file)) !== hash) throw new Error(name + ' changed');
      }
    } finally {
      await client.dispose();
    }
  }
} finally {
  await rm(stateDir, { recursive: true, force: true, maxRetries: 3 });
}
console.log(JSON.stringify(summary));
assert.equal(summary.documents, files.length);
