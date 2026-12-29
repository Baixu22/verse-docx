import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { resolveTableTargets } from './table-format.mjs';
import { convertMath } from './math-conversion.mjs';
import { creationBlocks, formattedCreate } from './compose-contracts.mjs';
import { expressions } from './compose.mjs';
import { createHash } from 'node:crypto';
import { createCatalog } from './catalog.mjs';
import { fail, tools } from './contracts.mjs';
import { audit, select } from './audit.mjs';
import { readers } from './views.mjs';
import { confirmImpact } from './impact.mjs';
import { advanceAnchors, currentTarget, prepareAnchors } from './anchors.mjs';
import { renderScope, requiresRenderedFile, fingerprint } from './render-scope.mjs';

function success(result, op) {
  const receipt = result?.receipt ?? result;
  if (
    receipt?.success === false ||
    result?.success === false ||
    receipt?.failure ||
    result?.failure ||
    ['failed', 'partial', 'rejected'].includes(receipt?.status)
  ) {
    const reason = receipt?.failure ?? result?.failure ?? receipt?.errors?.[0];
    fail(reason?.code ?? 'OPERATION_FAILED', reason?.message ?? op);
  }
  return receipt;
}

function checkBindings({ args, bind }, count) {
  for (const [key, path] of Object.entries(bind ?? {})) {
    if (Object.hasOwn(args, key)) fail('CONFLICTING_ARGUMENT', key);
    const step = path.split('.')[0];
    if (String(Number(step)) !== step || Number(step) >= count) fail('INVALID_BINDING', 'Reference a previous step.');
  }
}

function argumentsFrom({ args, bind }, receipts) {
  if (!bind) return args;
  const values = Object.entries(bind).map(([key, path]) => [key, select(receipts, path)]);
  return { ...args, ...Object.fromEntries(values) };
}

export async function bindDocument(client, doc, context = {}) {
  async function snapshot(version) {
    if (!context.exportSnapshot && !doc.openResult?.collaboration) {
      const result = await doc.export.toDocx({ mode: 'review-preserving' });
      return Buffer.from(result.contentBase64, 'base64');
    }
    const folder = await mkdtemp(join(tmpdir(), 'verse-copy-'));
    try {
      const output = join(folder, 'current.docx');
      if (context.exportSnapshot) await context.exportSnapshot({ doc, version, output });
      else if (!(await doc.save({ out: output, mode: 'review-preserving' })).saved)
        fail('SAVE_FAILED', 'The SDK did not confirm the snapshot.');
      return await readFile(output);
    } finally {
      await rm(folder, { recursive: true, force: true, maxRetries: 3 });
    }
  }
  const catalog = await createCatalog(client, doc, { snapshot, applySnapshot: context.applySnapshot });

  async function read({ op: name, args, path, pick }, scope) {
    const op = catalog.lookup(name, 'read');
    const input = await catalog.validate(op, args);
    // A projection or assertion must address the original row indices.
    if (name === 'verse.acceptance' && (path || pick) && !args?.evidenceMode) input.evidenceMode = 'full';
    const value = op.schema ? await readers[name](doc, input, scope) : await op.invoke(input);
    success(value, name);
    const selected = select(value, path);
    if (!pick) return selected;
    const project = (row) => Object.fromEntries(pick.map((field) => [field, select(row, field)]));
    return Array.isArray(selected) ? selected.map(project) : project(selected);
  }

  async function revision() {
    const info = await doc.info();
    if (info.revision == null) fail('REVISION_MISSING', 'The host did not return a revision.');
    return String(info.revision);
  }

  async function checkRevision(expected) {
    if ((await revision()) !== expected) fail('STALE_REVISION', 'Inspect the current version before retrying.');
  }

  const canExport = context.exportSnapshot || (!doc.openResult?.collaboration && doc.export?.toDocx);
  async function observe(queries, inspect) {
    if (context.sourceVersion || !canExport || !queries.some((q) => requiresRenderedFile(q, false)))
      return renderScope(context, inspect);
    const folder = await mkdtemp(join(tmpdir(), 'verse-observe-'));
    try {
      const sourceFile = join(folder, 'snapshot.docx');
      const version = await revision();
      if (context.exportSnapshot) {
        await context.exportSnapshot({ doc, version, output: sourceFile });
      } else {
        const data = await doc.export.toDocx({ mode: 'review-preserving' });
        await writeFile(sourceFile, Buffer.from(data.contentBase64, 'base64'), { mode: 0o600 });
      }
      await checkRevision(version);
      const sourceVersion = await fingerprint(sourceFile);
      return await renderScope({ ...context, sourceFile, sourceVersion }, inspect);
    } finally {
      await rm(folder, { recursive: true, force: true, maxRetries: 3 });
    }
  }

  async function verify(checks, details) {
    return observe(checks, (scope) => audit((query) => read(query, scope), checks, details));
  }

  async function edit(input) {
    if (!context.deferExactPostconditions && !canExport && input.after.some((check) => requiresRenderedFile(check, false)))
      fail('RENDER_SOURCE_MISSING', 'A live edit requires structural postconditions. Export and audit an isolated DOCX for exact evidence.');
    const generated = input.plan ? await readers['verse.repairPlan'](doc, input.plan) : undefined;
    const steps = generated?.steps ?? input.steps;
    if (!steps?.length) fail('EMPTY_PLAN', 'The requested repair plan matched no editable ranges.');
    let version = input.version;
    const applied = [];
    let skippedNoop = 0;
    const receipts = [];
    const prepared = [];
    for (const step of steps) {
      const { op: name, anchor, bind } = step;
      if (Object.hasOwn(formattedCreate, name) && (step.args.formatProfile !== undefined ||
          (name === 'create.table' && step.args.styleId !== undefined))) {
        if (anchor || bind) fail('INVALID_BINDING', 'Supply the formatted creation position before editing.');
        const args = creationBlocks(name, step.args);
        const compose = catalog.lookup('verse.compose', 'write');
        await catalog.validate(compose, args);
        prepared.push({ op: { ...compose, name }, step: { ...step, args } });
        continue;
      }
      const equation = name === 'verse.insertEquation';
      if (equation && (anchor || Object.keys(bind ?? {}).some((k) => k !== 'target')))
        fail('INVALID_BINDING', 'Only the target of an equation can be bound to an earlier block.');
      if (name === 'verse.compose' && (anchor || Object.keys(bind ?? {}).length))
        fail('INVALID_BINDING', 'Supply all composition blocks and the insertion position before editing.');
      if (name === 'tables.setCellContent' && (anchor || Object.keys(bind ?? {}).some((k) => k !== 'nodeId')))
        fail('INVALID_BINDING', 'Only nodeId may be bound for a rich cell.');
      const args = { ...step.args, ...bind };
      if (equation && bind?.target) {
        const match = /^(\d+)\.(paragraph|heading)$/u.exec(bind.target);
        if (!match || prepared[Number(match[1])]?.op.name !== 'create.' + match[2])
          fail('INVALID_BINDING', 'Bind target to i.paragraph or i.heading from a create step.');
        args.target = { kind: 'block', nodeType: match[2], nodeId: bind.target };
      }
      checkBindings(step, prepared.length);
      const op = catalog.lookup(name, 'write');
      if (
        anchor &&
        ['target', 'ref', 'in', 'blockId', 'start', 'end', 'expectedText'].some((key) => Object.hasOwn(args, key))
      )
        fail('CONFLICTING_TARGET', 'Specify an anchor or an SDK target.');
      await catalog.validate(op, anchor ? { ...args, target: {} } : args);
      prepared.push({ op, step, anchor });
    }
    for (const { op, args, bind, expectFrom } of [...(input.before ?? []), ...input.after]) {
      const reader = catalog.lookup(op, 'read');
      if (op === 'verse.submissionCheck' && bind)
        fail('INVALID_BINDING', 'Supply the complete submission profile before editing.');
      // A receipt may supply includeEvidence, but never the conditions that authorize a live edit.
      if (!bind || op === 'verse.acceptance') await catalog.validate(reader, args);
      if (op === 'verse.acceptance' && Object.keys(bind ?? {}).some((key) => key !== 'includeEvidence'))
        fail('INVALID_BINDING', 'Supply acceptance rules before editing.');
      if (expectFrom) await catalog.validate(catalog.lookup(expectFrom.op, 'read'), expectFrom.args);
      checkBindings({ args, bind }, prepared.length);
    }
    await checkRevision(version);
    if (input.before) {
      const preflight = await verify(input.before);
      if (!preflight.ok) fail('PRECONDITION_FAILED', 'The source does not match the requested conditions.', preflight);
    }
    await resolveTableTargets(doc, prepared);
    await prepareAnchors(doc, prepared);
    const verifyImpact = await confirmImpact(doc, steps, input.confirmImpact);
    const converted = await convertMath(steps.flatMap(({ op, args }) => {
      if (op === 'verse.insertEquation') return [args];
      if (op === 'verse.compose') return expressions(args.blocks);
      if (op === 'tables.setCellContent') return expressions([args]);
      return [];
    }));
    for (const [index, { op, step, anchor, selection }] of prepared.entries()) {
      try {
        const args = argumentsFrom(step, receipts);
        const params = { ...args, expectedRevision: version };
        if (anchor) {
          params.target = await currentTarget(doc, selection);
          if (op.name === 'replace') params.expectedText = anchor.text;
        }
        await checkRevision(version);
        let result, receipt;
        try {
          result = await (op.schema ? op.invoke(params, converted) : op.invoke(params));
          receipt = success(result, op.name);
        } catch (error) {
          const policy = step.onNoop ?? input.onNoop ?? (/^set[A-Z]/u.test(op.name.split('.').at(-1)) ? 'skip' : 'fail');
          if (error.code !== 'NO_OP' || policy !== 'skip') throw error;
          await checkRevision(version);
          // Preserve the step index. Never invent a bindable result for a skipped mutation.
          receipts.push(undefined);
          skippedNoop++;
          continue;
        }
        receipts.push(result);
        applied.push({ op: op.name, changeMode: receipt?.appliedChangeMode });
        // SDK 2.26 can keep stale match text across consecutive writes. Advance the
        // query index at each revision before resolving a later target or check.
        await doc.query.match({ select: { type: 'text', mode: 'regex', pattern: '.+' }, limit: 1 });
        const current = await revision();
        if (result?.document?.revision != null && current !== String(result.document.revision))
          fail('STALE_REVISION', 'Another change followed this operation.');
        version = current;
        if (selection) advanceAnchors(selection, args.text);
      } catch (error) {
        throw Object.assign(error, { details: { ...error.details, step: index, op: op.name, applied, lastVerifiedRevision: version } });
      }
    }
    try {
      const after = input.after.map(({ bind, ...check }) => ({
        ...check,
        args: argumentsFrom({ ...check, bind }, receipts),
      }));
      const impact = await verifyImpact?.(doc);
      const immediate = context.deferExactPostconditions
        ? after.filter((check) => !requiresRenderedFile(check, true))
        : after;
      const checks = await verify(immediate, input.details);
      if (!checks.ok) fail('POSTCONDITION_FAILED', 'The modified document failed verification.', { checks });
      await checkRevision(version);
      if (verifyImpact) context.onImpact?.(verifyImpact);
      return { version, applied, skippedNoop, checks, after, ...(generated && { plan: generated }), ...(impact && { impact }) };
    } catch (error) {
      throw Object.assign(error, { details: { ...error.details, applied, lastVerifiedRevision: version } });
    }
  }

  return async function run(name, request = {}) {
    if (!Object.hasOwn(tools, name)) fail('UNKNOWN_TOOL', name);
    const input = tools[name][1].parse(request);
    if (name === 'edit') {
      if (input.output) fail('BOUND_DOCUMENT', 'For a bound handle, save through its owner.');
      if (input.finalize) fail('RENDER_SOURCE_MISSING', 'For exact TOC page numbers, export this revision through its owner and finalize the DOCX file.');
      return edit(input);
    }
    const version = await revision();
    const result =
      name === 'catalog'
        ? await catalog.project(input)
        : name === 'audit'
          ? await verify(input.checks, input.details)
          : await observe([input], (scope) => read(input, scope));
    await checkRevision(version);
    const chunk = input.chunk;
    if (chunk) {
      if (chunk.version !== (context.sourceVersion ?? version)) fail('STALE_REVISION', 'Read the current version before resuming.');
      const json = JSON.stringify(result);
      const digest = createHash('sha256').update(json).digest('hex');
      if ((chunk.offset || chunk.digest) && chunk.digest !== digest) fail('EVIDENCE_CHANGED', 'Select a stable evidence path and restart from offset zero.');
      const text = json.slice(chunk.offset, chunk.offset + chunk.length);
      const end = chunk.offset + text.length;
      return { version, result: { digest, text, total: json.length, nextOffset: end < json.length ? end : undefined } };
    }
    return { version, result };
  };
}
