import { fail } from './contracts.mjs';

// Multi-operation edits pin each native call to the last confirmed revision.
export function sequence(doc, expectedRevision) {
  let version = expectedRevision;
  const applied = [];
  async function invoke(op, args, allowNoop = false) {
    try {
      const [group, name] = op.split('.');
      const result = await doc[group][name]({ ...args, expectedRevision: version });
      const receipt = result.receipt ?? result;
      if (receipt.failure || receipt.success === false)
        fail(receipt.failure?.code ?? 'OPERATION_FAILED', receipt.failure?.message ?? op);
      const next = String(Number(version) + 1);
      const observed = String((await doc.info()).revision);
      if (observed === version && allowNoop) return;
      applied.push(op);
      if (observed !== next) fail('STALE_REVISION', 'Unexpected revision after ' + op);
      version = observed;
      return result;
    } catch (error) {
      if (allowNoop && error.code === 'NO_OP' && String((await doc.info()).revision) === version) return;
      throw Object.assign(error, { details: { ...error.details, substeps: applied, revision: version } });
    }
  }
  return { invoke, finish: () => ({ success: true, document: { revision: version }, changed: applied.length }) };
}
