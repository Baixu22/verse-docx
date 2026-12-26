import { createCatalog } from './catalog.mjs';
import { fail, tools } from './contracts.mjs';
import { audit, select } from './audit.mjs';
import { readers, resolveAnchor } from './views.mjs';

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
  const catalog = await createCatalog(client, doc);

  async function read({ op: name, args, path, pick }) {
    const op = catalog.lookup(name, 'read');
    const input = await catalog.validate(op, args);
    const value = op.schema ? await readers[name](doc, input, context) : await op.invoke(input);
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

  async function edit(input) {
    const generated = input.plan ? await readers['verse.repairPlan'](doc, input.plan) : undefined;
    const steps = generated?.steps ?? input.steps;
    if (!steps?.length) fail('EMPTY_PLAN', 'The requested repair plan matched no editable ranges.');
    let version = input.version;
    const applied = [];
    const receipts = [];
    const prepared = [];
    for (const step of steps) {
      const { op: name, anchor, bind } = step;
      const args = { ...step.args, ...bind };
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
      if (!bind) await catalog.validate(reader, args);
      if (expectFrom) await catalog.validate(catalog.lookup(expectFrom.op, 'read'), expectFrom.args);
      checkBindings({ args, bind }, prepared.length);
    }
    await checkRevision(version);
    if (input.before) {
      const preflight = await audit(read, input.before);
      if (!preflight.ok) fail('PRECONDITION_FAILED', 'The source does not match the requested conditions.', preflight);
    }
    for (const [index, { op, step, anchor }] of prepared.entries()) {
      try {
        const args = argumentsFrom(step, receipts);
        const params = { ...args, expectedRevision: version };
        if (anchor) {
          params.target = (await resolveAnchor(doc, anchor)).target;
          if (op.name === 'replace') params.expectedText = anchor.text;
        }
        await checkRevision(version);
        const result = await op.invoke(params);
        const receipt = success(result, op.name);
        receipts.push(result);
        applied.push({ op: op.name, changeMode: receipt?.appliedChangeMode });
        // SDK 2.26 can keep stale match text across consecutive writes. Advance the
        // query index at each revision before resolving a later target or check.
        await doc.query.match({ select: { type: 'text', mode: 'regex', pattern: '.+' }, limit: 1 });
        const current = await revision();
        if (result?.document?.revision != null && current !== String(result.document.revision))
          fail('STALE_REVISION', 'Another change followed this operation.');
        version = current;
      } catch (error) {
        throw Object.assign(error, { details: { step: index, op: op.name, applied } });
      }
    }
    try {
      const after = input.after.map(({ bind, ...check }) => ({
        ...check,
        args: argumentsFrom({ ...check, bind }, receipts),
      }));
      const checks = await audit(read, after, input.details);
      if (!checks.ok) fail('POSTCONDITION_FAILED', 'The modified document failed verification.', { checks });
      await checkRevision(version);
      return { version, applied, checks, after, ...(generated && { plan: generated }) };
    } catch (error) {
      throw Object.assign(error, { details: { ...error.details, applied } });
    }
  }

  return async function run(name, request = {}) {
    if (!Object.hasOwn(tools, name)) fail('UNKNOWN_TOOL', name);
    const input = tools[name][1].parse(request);
    if (name === 'edit') {
      if (input.output) fail('BOUND_DOCUMENT', 'For a bound handle, save through its owner.');
      return edit(input);
    }
    const version = await revision();
    const result =
      name === 'catalog'
        ? select(await catalog.describe(input), input.path)
        : name === 'audit'
          ? await audit(read, input.checks, input.details)
          : await read(input);
    await checkRevision(version);
    return { version, result };
  };
}
