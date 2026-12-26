import { createHash } from 'node:crypto';
import { createReadStream } from 'node:fs';
import { copyFile, link, mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, dirname, extname, join, resolve } from 'node:path';
import { SuperDocClient } from '@superdoc/sdk';
import { fail, tools } from './contracts.mjs';
import { bindDocument } from './session.mjs';
import { inlineEvidence } from './views.mjs';

async function fingerprint(file) {
  if (!file) return 'new';
  const hash = createHash('sha256');
  for await (const part of createReadStream(file)) hash.update(part);
  return hash.digest('hex');
}

async function withDoc(client, file, fn) {
  const doc = await client.open(file ? { doc: file } : {});
  try {
    return await fn(doc, await bindDocument(client, doc, { sourceFile: file }));
  } finally {
    await doc.close({ discard: true });
  }
}

async function snapshot(doc) {
  const { counts } = await doc.info();
  const { blocks, total } = await doc.blocks.list({ includeText: true });
  if (blocks.length !== total) fail('INCOMPLETE_PAGE', 'Incomplete block list.');
  return {
    counts,
    blocks: new Map(blocks.map((b) => [b.nodeId, [b.nodeType, b.styleId, b.text]])),
    inline: await inlineEvidence(doc),
  };
}

function changedKeys(a, b) {
  return [...new Set([...a.keys(), ...b.keys()])].filter(
    (id) => JSON.stringify(a.get(id)) !== JSON.stringify(b.get(id)),
  );
}

function differences(from, to) {
  const counts = {};
  for (const [key, v] of Object.entries(to.counts)) {
    if (v !== from.counts[key]) counts[key] = [from.counts[key], v];
  }
  const changed = changedKeys(from.blocks, to.blocks);
  const spans = changedKeys(from.inline.byBlock, to.inline.byBlock);
  const order = [...from.blocks.keys()].filter((id) => to.blocks.has(id));
  const reordered = [...to.blocks.keys()].filter((id) => from.blocks.has(id)).some((id, i) => order[i] !== id);
  return {
    counts,
    changedBlocks: changed.length,
    examples: changed.slice(0, 8),
    reordered,
    changedRunRangesOrStyles: spans.length,
    runExamples: spans.slice(0, 8),
    incompleteRunEvidence: from.inline.incomplete || to.inline.incomplete,
  };
}

function docx(file) {
  if (extname(file).toLowerCase() !== '.docx') fail('INVALID_PATH', 'Expected a .docx file.');
  return resolve(file);
}

async function editFile(client, source, input, dir) {
  const copy = source && join(dir, 'source.docx');
  if (source) await copyFile(source, copy);
  if ((await fingerprint(copy)) !== input.version) fail('STALE_SOURCE', 'Inspect the current file before editing.');
  const candidate = join(dir, 'candidate.docx');
  const { applied, initial, modified, after, plan } = await withDoc(client, copy, async (doc, run) => {
    const initial = await snapshot(doc);
    const { revision } = await doc.info();
    const { applied, after, plan } = await run('edit', { ...input, version: String(revision), output: undefined });
    const modified = await snapshot(doc);
    const saved = await doc.save({ out: candidate });
    if (!saved.saved) fail('SAVE_FAILED', 'SDK did not confirm the save.');
    return { applied, initial, modified, after, plan };
  });

  const { checks, final } = await withDoc(client, candidate, async (doc, run) => {
    const { result: checks } = await run('audit', { checks: after, details: input.details });
    if (!checks.ok) fail('REOPEN_FAILED', 'Saved document failed verification.', checks);
    return { checks, final: await snapshot(doc) };
  });
  const version = await fingerprint(candidate);
  if ((await fingerprint(source)) !== input.version) fail('STALE_SOURCE', 'The source changed during verification.');
  // Same-volume publication fails atomically if another writer claimed this filename.
  if (input.output) await link(candidate, docx(input.output));
  return {
    status: input.output ? 'saved' : 'preview',
    sourceVersion: input.version,
    applied,
    ...(plan && { plan }),
    checks,
    changes: differences(initial, final),
    saveDifferences: differences(modified, final),
    ...(input.output && { output: basename(input.output), version }),
  };
}

// A null source requests a blank document from the SDK.
export async function runFile(source, name, request = {}) {
  if (!Object.hasOwn(tools, name)) fail('UNKNOWN_TOOL', name);
  if (source !== null) source = docx(source);
  const input = tools[name][1].parse(request);
  const parent = input.output ? dirname(docx(input.output)) : tmpdir();
  const dir = await mkdtemp(join(parent, '.verse-docx-'));
  try {
    const client = new SuperDocClient({ stateDir: dir, startupTimeoutMs: 30000 });
    try {
      await client.connect();
      if (name === 'edit') return await editFile(client, source, input, dir);
      const version = await fingerprint(source);
      const { result } = await withDoc(client, source, (_, run) => run(name, input));
      if ((await fingerprint(source)) !== version) fail('STALE_SOURCE', 'The file changed during the read.');
      return { version, result };
    } finally {
      await client.dispose();
    }
  } finally {
    await rm(dir, { recursive: true, force: true, maxRetries: 3 });
  }
}
