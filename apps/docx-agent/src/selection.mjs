import { isDeepStrictEqual } from 'node:util';
import { fail } from './contracts.mjs';

const properties = new Map([
  ['fontSizePt', 'fontSize'],
  ['fontFamily', 'fontFamily'],
  ['bold', 'bold'],
  ['italic', 'italic'],
  ['strike', 'strike'],
  ['underline', 'underline'],
]);
const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

// Empty placeholder runs can contain default booleans. Re-read the original
// selection and retain only properties that the SDK reports as uniform.
export async function selectionRuns(doc, target, block, keys) {
  const { range, text, blockId } = block;
  const names = keys.filter((key) => properties.has(key));
  const fallback = { range, values: {} };
  if (
    target?.kind !== 'selection' ||
    target.start?.blockId !== blockId ||
    target.end?.blockId !== blockId ||
    range.start !== target.start.offset ||
    range.end !== target.end.offset ||
    !names.length
  )
    return [{ ...fallback, reason: 'SELECTION_UNAVAILABLE' }];

  let remaining = 129;
  let boundaries;
  const parts = [];
  async function visit(start, end) {
    if (remaining-- === 0) fail('SPLIT_LIMIT', 'Narrow this selection.');
    const { properties: result } = await doc.format.readSelection({
      target: { ...target, start: { ...target.start, offset: start }, end: { ...target.end, offset: end } },
      view: 'effective',
      keys: names.map((key) => properties.get(key)),
    });
    const values = {};
    const mixed = [];
    for (const key of names) {
      const property = result[properties.get(key)];
      if (property?.state === 'uniform') values[key] = property.value;
      if (property?.state === 'mixed') mixed.push(key);
    }
    if (start === range.start && end === range.end) fallback.values = values;
    if (!mixed.length) {
      const last = parts.at(-1);
      if (last && isDeepStrictEqual(last.values, values)) last.range.end = end;
      else parts.push({ range: { start, end }, values });
      return;
    }
    // The offsets are UTF-16 offsets in the matched block. Keep a grapheme
    // intact even when it contains more than one Unicode code point.
    if (text.length !== range.end - range.start) fail('OFFSET_MISMATCH', 'Cannot subdivide this selection.');
    boundaries ??= graphemes.segment(text);
    const middle = boundaries.containing(Math.floor((start + end) / 2) - range.start);
    let split = range.start + middle.index;
    if (split === start) split += middle.segment.length;
    if (split <= start || split >= end) fail('MIXED_GRAPHEME', 'Formatting differs within a grapheme.');
    await visit(start, split);
    await visit(split, end);
    // Hidden field content can affect the parent without appearing in its text.
    // Only accept a partition that explains every mixed property.
    const local = parts.filter((p) => p.range.end > start);
    for (const key of mixed) {
      if (!local.some((p) => !isDeepStrictEqual(p.values[key], local[0].values[key])))
        fail('MIXED_UNRESOLVED', 'The subranges do not explain the mixed property.');
    }
  }
  try {
    await visit(range.start, range.end);
    return parts;
  } catch (error) {
    return [{ ...fallback, reason: error.code ?? 'SELECTION_UNAVAILABLE' }];
  }
}
