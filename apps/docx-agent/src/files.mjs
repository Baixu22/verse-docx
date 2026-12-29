import { copyFile, link, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, dirname, extname, join, resolve } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { SuperDocClient } from '@superdoc/sdk';
import { fail, tools } from './contracts.mjs';
import { createCatalog } from './catalog.mjs';
import { bindDocument } from './session.mjs';
import { inlineEvidence } from './views.mjs';
import { collectBlocks } from './inventory.mjs';
import { listRows, paragraphFlow, sectionId, sectionRows } from './impact.mjs';
import { fingerprint } from './render-scope.mjs';
import { refreshToc } from './toc-refresh.mjs';

async function withDoc(client, file, fn, context) {
  const doc = await client.open(file ? { doc: file } : {});
  try {
    return await fn(doc, await bindDocument(client, doc, { sourceFile: file, ...context }));
  } finally {
    await doc.close({ discard: true });
  }
}

async function snapshot(doc) {
  const { counts } = await doc.info();
  const blocks = await collectBlocks(doc);
  const model = await doc.get({ options: { includeResolved: true, includeProvenance: false } });
  return {
    counts,
    blocks: new Map(blocks.map((b) => [b.nodeId, [b.nodeType, b.styleId, b.text]])),
    inline: await inlineEvidence(doc),
    lists: new Map((await listRows(doc)).map((row) => [row.nodeId, row])),
    sections: new Map((await sectionRows(doc)).map((row) => [sectionId(row), row])),
    flow: paragraphFlow(model),
  };
}

function changedKeys(a, b) {
  return [...new Set([...a.keys(), ...b.keys()])].filter(
    (id) => !isDeepStrictEqual(a.get(id), b.get(id)),
  );
}

function differences(from, to, details) {
  const counts = {};
  for (const [key, v] of Object.entries(to.counts)) {
    if (v !== from.counts[key]) counts[key] = [from.counts[key], v];
  }
  const changed = changedKeys(from.blocks, to.blocks);
  const spans = changedKeys(from.inline.byBlock, to.inline.byBlock);
  const lists = changedKeys(from.lists, to.lists);
  const sections = changedKeys(from.sections, to.sections);
  const flow = changedKeys(from.flow, to.flow);
  const order = [...from.blocks.keys()].filter((id) => to.blocks.has(id));
  const reordered = [...to.blocks.keys()].filter((id) => from.blocks.has(id)).some((id, i) => order[i] !== id);
  return {
    counts,
    changedBlocks: changed.length,
    ...(details && { examples: changed.slice(0, 8) }),
    reordered,
    changedRunRangesOrStyles: spans.length,
    ...(details && { runExamples: spans.slice(0, 8) }),
    changedListItems: lists.length,
    ...(details && { listExamples: lists.slice(0, 8) }),
    changedSections: sections.length,
    ...(details && { sectionExamples: sections.slice(0, 8) }),
    changedParagraphFlow: flow.length,
    ...(details && { flowExamples: flow.slice(0, 8) }),
    ...(details && { incompleteRunEvidence: from.inline.incomplete || to.inline.incomplete }),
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
  const finalizeOnly = !input.steps && !input.plan;
  if (finalizeOnly && !copy) fail('RENDER_SOURCE_MISSING', 'TOC finalization requires an existing DOCX.');
  const candidate = join(dir, 'candidate.docx');
  let verifyImpact;
  const { applied, initial, modified, after, plan, skippedNoop = 0 } = await withDoc(client, copy, async (doc, run) => {
    const initial = await snapshot(doc);
    if (finalizeOnly) {
      if (input.before) {
        const { result: checks } = await run('audit', { checks: input.before });
        if (!checks.ok) fail('PRECONDITION_FAILED', 'The source does not match the requested conditions.', checks);
      }
      // 原样复制文档包，避免非目录部分被 SDK 重新序列化。
      await copyFile(copy, candidate);
      return { applied: [], initial, modified: initial, after: input.after };
    }
    const { revision } = await doc.info();
    const { applied, after, plan, skippedNoop } = await run('edit', { ...input, finalize: undefined, version: String(revision), output: undefined });
    const modified = await snapshot(doc);
    const saved = await doc.save({ out: candidate, mode: 'review-preserving' });
    if (!saved.saved) fail('SAVE_FAILED', 'SDK did not confirm the save.');
    return { applied, initial, modified, after, plan, skippedNoop };
  }, {
    sourceVersion: source ? input.version : undefined,
    deferExactPostconditions: true,
    onImpact: (verify) => { verifyImpact = verify; },
  });

  const finalization = input.finalize && { tocPageNumbers: await refreshToc(candidate, undefined, input.finalize) };
  const version = await fingerprint(candidate);
  if (finalization && finalization.tocPageNumbers.sourceSha256 !== version)
    fail('STALE_CANDIDATE', 'The candidate changed after finalization.');
  const { checks, final, impact } = await withDoc(client, candidate, async (doc, run) => {
    const { result: checks } = await run('audit', { checks: after, details: input.details });
    if (!checks.ok) fail('REOPEN_FAILED', 'Saved document failed verification.', checks);
    return { checks, final: await snapshot(doc), impact: await verifyImpact?.(doc) };
  }, { sourceVersion: version, engine: input.finalize?.engine });
  if ((await fingerprint(candidate)) !== version) fail('STALE_CANDIDATE', 'The candidate changed during verification.');
  if ((await fingerprint(source)) !== input.version) fail('STALE_SOURCE', 'The source changed during verification.');
  // Same-volume publication fails atomically if another writer claimed this filename.
  if (input.output) await link(candidate, docx(input.output));
  return {
    status: input.output ? 'saved' : 'preview',
    sourceVersion: input.version,
    applied, skippedNoop,
    ...(plan && { plan }),
    ...(impact && { impact }),
    ...(finalization && { finalization }),
    checks,
    changes: differences(initial, final, input.details),
    ...(initial.inline.incomplete || modified.inline.incomplete || final.inline.incomplete ? { incompleteRunEvidence: true } : {}),
    saveDifferences: differences(modified, final, input.details),
    ...(input.output && { output: basename(input.output), version }),
  };
}

// A persistent owner only publishes explicitly audited revisions, never on EOF.
export async function withSession(source, consume) {
  const folder = await mkdtemp(join(tmpdir(), 'verse-session-'));
  const client = new SuperDocClient({ stateDir: folder, startupTimeoutMs: 30000 });
  try {
    await client.connect();
    const copy = source && join(folder, 'session.docx');
    if (source) await copyFile(docx(source), copy);
    const original = await fingerprint(copy);
    await withDoc(client, copy, async (doc, run) => {
      const ensure = async (version) => {
        if (String((await doc.info()).revision) !== version) fail('STALE_REVISION', 'Read the current session revision.');
        if ((await fingerprint(source)) !== original) fail('STALE_SOURCE', 'The source file changed.');
      };
      await consume(async (tool, request) => {
        if (tool !== 'save') return run(tool, request);
        const { version, output, after, finalize, ...rest } = request;
        if (!output || !version || Object.keys(rest).length) fail('INVALID_REQUEST', 'Supply version, output, after and optional finalize.');
        if (finalize) tools.edit[1].parse({ version, output, after, finalize });
        const { checks } = tools.audit[1].parse({ checks: after });
        await ensure(version);
        const dest = docx(output);
        const staging = await mkdtemp(join(dirname(dest), '.verse-export-'));
        try {
          const file = join(staging, 'snapshot.docx');
          const data = await doc.export.toDocx({ mode: 'review-preserving' });
          await writeFile(file, Buffer.from(data.contentBase64, 'base64'));
          const finalization = finalize && await refreshToc(file, undefined, finalize);
          const sha256 = await fingerprint(file);
          const verified = await withDoc(client, file, (_, inspect) => inspect('audit', { checks }),
            { sourceVersion: sha256, engine: finalize?.engine });
          if (!verified.result.ok) fail('REOPEN_FAILED', 'The exported revision failed verification.', verified.result);
          await ensure(version);
          if (await fingerprint(file) !== sha256) fail('STALE_CANDIDATE', 'Export changed during verification.');
          await link(file, dest);
          return { status: 'saved', version, sha256, output: basename(dest), checks: verified.result, finalization };
        } finally {
          await rm(staging, { recursive: true, force: true, maxRetries: 3 });
        }
      });
    });
  } finally {
    try { await client.dispose(); }
    finally { await rm(folder, { recursive: true, force: true, maxRetries: 3 }); }
  }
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
      if (name === 'catalog' && !source && (input.op || input.ops)) {
        const catalog = await createCatalog(client);
        return { version: 'new', result: await catalog.project(input) };
      }
      if (name === 'edit') return await editFile(client, source, input, dir);
      const version = await fingerprint(source);
      const { result } = await withDoc(client, source, (_, run) => run(name, input), { sourceVersion: source ? version : undefined });
      if ((await fingerprint(source)) !== version) fail('STALE_SOURCE', 'The file changed during the read.');
      return { version, result };
    } finally {
      await client.dispose();
    }
  } finally {
    await rm(dir, { recursive: true, force: true, maxRetries: 3 });
  }
}
