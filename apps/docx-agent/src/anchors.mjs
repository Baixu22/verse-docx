import { isDeepStrictEqual } from 'node:util';
import { fail } from './contracts.mjs';
import { anchorContext, resolveAnchor } from './views.mjs';

function validateSelection(target, point) {
  if (target?.kind !== 'selection' || target.start?.blockId !== point.blockId ||
      target.end?.blockId !== point.blockId || target.start.offset !== point.start ||
      target.end.offset !== point.start + point.text.length)
    fail('ANCHOR_RANGE_MISMATCH', 'The SDK selection does not match the requested text range.');
}

// Resolve against a single base revision, never against text introduced by a previous step.
// Keep execution order and receipt indices intact; shift only disjoint, verified selections.
export async function prepareAnchors(doc, prepared) {
  const groups = [];
  for (const [index, entry] of prepared.entries()) {
    if (!entry.anchor) continue;
    try {
      const { point, target } = await resolveAnchor(doc, entry.anchor);
      validateSelection(target, point);
      const story = target.story ?? target.start.story ?? point.in;
      let group = groups.find((item) => item.blockId === point.blockId && isDeepStrictEqual(item.story, story));
      if (!group) {
        group = { blockId: point.blockId, story, ranges: [] };
        groups.push(group);
      }
      if (index > 0) {
        group.expected ??= await anchorContext(doc, point);
        if (group.expected.slice(point.start, point.start + point.text.length) !== point.text)
          fail('ANCHOR_CONTEXT_CHANGED', 'The original block does not contain the selected text at that position.');
      }
      for (const earlier of group.ranges) {
        const previous = earlier.point;
        if (earlier.replaces && previous.start < point.start + point.text.length &&
            point.start < previous.start + previous.text.length)
          fail('OVERLAPPING_TARGET', 'A replacement would consume a later selection. Re-plan after it.', { earlierStep: earlier.index });
      }
      const range = { index, point, replaces: entry.op.name === 'replace' };
      group.ranges.push(range);
      entry.selection = { group, range, target };
    } catch (error) {
      throw Object.assign(error, { details: { ...error.details, step: index, op: entry.op.name, applied: [] } });
    }
  }
}

export async function currentTarget(doc, { range, group, target }) {
  if (!range.index) return target;
  if (await anchorContext(doc, range.point) !== group.expected)
    fail('ANCHOR_CONTEXT_CHANGED', 'Block text changed outside the predicted edits. Inspect the applied prefix and re-plan.');
  const current = await resolveAnchor(doc, range.point);
  validateSelection(current.target, range.point);
  if (!isDeepStrictEqual(current.target.story ?? current.target.start.story, target.story ?? target.start.story))
    fail('ANCHOR_CONTEXT_CHANGED', 'The original selection resolved to a different story.');
  return current.target;
}

export function advanceAnchors({ group, range }, text) {
  if (!range.replaces || group.expected === undefined || typeof text !== 'string') return;
  const { point } = range;
  const end = point.start + point.text.length;
  group.expected = group.expected.slice(0, point.start) + text + group.expected.slice(end);
  for (const next of group.ranges) {
    if (next.index > range.index && next.point.start >= end) next.point.start += text.length - point.text.length;
  }
}
