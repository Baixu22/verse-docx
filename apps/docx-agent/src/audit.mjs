import { isDeepStrictEqual } from 'node:util';
import { fail, problem } from './contracts.mjs';

export function select(data, path) {
  if (!path) return data;
  function walk(value, [key, ...tail]) {
    if (key === undefined) return value;
    if (key === '*' && Array.isArray(value)) return value.map((child) => walk(child, tail));
    if (value == null || !Object.hasOwn(value, key) || value[key] === undefined) fail('MISSING_VALUE', path);
    return walk(value[key], tail);
  }
  return walk(data, path.split('.'));
}

export function equalObservation(actual, expected, tolerance) {
  if (tolerance === undefined) return isDeepStrictEqual(actual, expected);
  if (!Number.isFinite(actual) || !Number.isFinite(expected)) return false;
  // Compare against the inclusive endpoints: subtracting two rounded inch values can
  // put an exact half-twip boundary just beyond the tolerance.
  return actual >= expected - tolerance && actual <= expected + tolerance;
}

function evaluate(value, { expect, compare, tolerance }) {
  if (value === undefined || (value === null && expect !== null)) fail('MISSING_VALUE', 'Evidence is missing.');
  const numeric = typeof expect === 'number' && typeof value === 'number';
  const equal = (v) => equalObservation(v, expect, tolerance);
  if (compare === 'every') {
    if (!Array.isArray(value) || !value.length || value.some((v) => v == null && expect !== null))
      fail('MISSING_VALUE', 'A non-empty array with complete observations is required.');
    if (tolerance !== undefined && (typeof expect !== 'number' || value.some((v) => typeof v !== 'number')))
      fail('TYPE_MISMATCH', 'Tolerance requires numbers.');
    return value.every(equal);
  }
  if (tolerance !== undefined && (!numeric || compare !== 'eq'))
    fail('TYPE_MISMATCH', 'Tolerance requires numeric equality.');
  if (compare === 'eq') return equal(value);
  if (compare === 'contains') {
    if (typeof value === 'string' && typeof expect === 'string') return value.includes(expect);
    if (Array.isArray(value)) return value.some((v) => isDeepStrictEqual(v, expect));
  }
  if (numeric && compare === 'gte') return value >= expect;
  if (numeric && compare === 'lte') return value <= expect;
  fail('TYPE_MISMATCH', 'Check the comparison and types.');
}

function requireCoverage(data, { op, path, args }) {
  const list = path?.startsWith('outline.') ? data?.outline : data;
  const items = list?.items ?? list?.blocks;
  if (
    list?.next != null ||
    list?.hasMore === true ||
    list?.page?.offset > 0 ||
    args?.offset > 0 ||
    (Array.isArray(items) && items.length < list.total)
  ) {
    fail('INCOMPLETE_PAGE', 'A collection check requires all rows. Increase the limit or narrow the selector.');
  }
  requireFormat(data, op);
}

function requireFormat(data, op) {
  if (
    (op === 'verse.profile' || op === 'verse.ranges') &&
    (data.unresolvedPages || data.blocksWithoutRuns || data.missing)
  ) {
    fail('INCOMPLETE_FORMAT', 'Inspect the unresolved properties before checking the complete set.', data.gaps);
  }
}

async function everyPage(fetch, { op, args, path }) {
  const outline = op === 'verse.overview' && path?.startsWith('outline.items.*');
  if (args.offset || !op.startsWith('verse.') || !(outline || path?.startsWith('items.*'))) {
    const data = await fetch(op, args);
    requireCoverage(data, { op, path, args });
    return data;
  }
  const items = [];
  let first, total;
  do {
    const data = await fetch(op, { ...args, offset: items.length, limit: 100 });
    first ??= data;
    const page = outline ? data.outline : data;
    total ??= page.total;
    if (
      !Array.isArray(page.items) ||
      !Number.isInteger(total) ||
      page.total !== total ||
      (!page.items.length && items.length < total)
    )
      fail('INCOMPLETE_PAGE', 'No complete result set.');
    items.push(...page.items);
    if (items.length > total || (items.length < total ? page.next !== items.length : page.next != null))
      fail('INCOMPLETE_PAGE', 'Inconsistent pagination.');
  } while (items.length < total);
  const merged = outline ? { ...first, outline: { items, total } } : { ...first, items, next: undefined };
  requireCoverage(merged, { op, path, args });
  return merged;
}

export async function audit(read, checks, details = false) {
  const totals = { passed: 0, failed: 0, unknown: 0 };
  const results = [];
  const reads = new Map();
  const fetch = async (op, args) => {
    const key = JSON.stringify([op, args]);
    if (!reads.has(key)) reads.set(key, await read({ op, args }));
    return reads.get(key);
  };
  async function observe(query) {
    const { op, args, path, compare } = query;
    if (op === 'verse.acceptance' && path !== 'ok') return fetch(op, { ...args, evidenceMode: 'full' });
    if (compare === 'every' || /^(?:outline\.)?(?:items|blocks)\.\*(?:\.|$)/.test(path)) return everyPage(fetch, query);
    const data = await fetch(op, args);
    if (path === 'total' || (op === 'verse.ranges' && args.where && path?.startsWith('items.')))
      requireFormat(data, op);
    return data;
  }
  for (const [index, check] of checks.entries()) {
    const { id, op, path, expectFrom } = check;
    let result;
    try {
      const expect = expectFrom ? select(await observe(expectFrom), expectFrom.path) : check.expect;
      if (expectFrom && expect == null) fail('MISSING_VALUE', 'Reference evidence is missing.');
      const data = await observe(check);
      const actual = select(data, path);
      const passed = evaluate(actual, { ...check, expect });
      result = { status: passed ? 'passed' : 'failed', actual, expect };
      if (op === 'verse.acceptance' && path === 'ok' && expect === true && !passed) {
        if (data.unknown > 0 && data.failed === 0) result.status = 'unknown';
        result.rules = data.results.filter((rule) => rule.status !== 'passed').map(
          ({ id, kind, status, message, evidence }) => ({ id, kind, status, message, evidence }),
        );
      }
      const pairwise =
        check.compare === 'eq' && Array.isArray(actual) && Array.isArray(expect) && (!passed || actual.length > 10);
      if (check.compare === 'every' || pairwise) {
        const rows = path?.startsWith('outline.items.*')
          ? data.outline.items
          : path?.startsWith('items.*')
            ? data.items
            : path?.startsWith('blocks.*')
              ? data.blocks
              : undefined;
        const examples = [];
        let mismatches = 0;
        const count = pairwise ? Math.max(actual.length, expect.length) : actual.length;
        for (let i = 0; i < count; i++) {
          const value = actual[i];
          if (
            pairwise
              ? i < actual.length && i < expect.length && isDeepStrictEqual(value, expect[i])
              : evaluate(value, { compare: 'eq', expect, tolerance: check.tolerance })
          )
            continue;
          mismatches++;
          if (examples.length >= 5) continue;
          const row = rows?.[i];
          examples.push({
            index: i,
            actual: value,
            ...(pairwise && { expect: expect[i] }),
            nodeId: row?.nodeId,
            blockId: row?.blockId ?? row?.anchor?.blockId ?? row?.example?.blockId,
            row: row?.row,
            column: row?.column,
            start: row?.anchor?.start ?? row?.range?.start ?? row?.example?.range?.start,
            end: row?.end ?? row?.range?.end ?? row?.example?.range?.end,
          });
        }
        result = {
          status: result.status,
          ...(pairwise ? { expectedCount: expect.length } : { expect }),
          observed: actual.length,
          mismatches,
          examples,
        };
      }
    } catch (error) {
      result = { status: 'unknown', error: problem(error) };
    }
    totals[result.status]++;
    if (details || result.status !== 'passed') results.push({ id: id ?? index, op, path, ...result });
  }
  return { ok: totals.passed === checks.length, ...totals, results };
}
