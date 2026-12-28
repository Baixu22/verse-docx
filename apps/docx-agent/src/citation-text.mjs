export function citationNumbers(text) {
  const values = [];
  for (const part of text.split(/[,，、;；]/u)) {
    const match = /^\s*(\d+)(?:\s*[-–—]\s*(\d+))?\s*$/u.exec(part);
    if (!match) return;
    const start = Number(match[1]), end = Number(match[2] ?? match[1]);
    if (!start || !Number.isSafeInteger(end) || start > end || values.length + end - start > 1000) return;
    for (let i = start; i <= end; i++) values.push(i);
  }
  return values;
}

// Normalize only the bracket glyphs so offsets stay in the original UTF-16 coordinate space.
export function* numericBrackets(text) {
  const normalized = text.replaceAll('［', '[').replaceAll('］', ']');
  for (const match of normalized.matchAll(/\[([^\]]*)\](?:\s*[-–—]\s*\[(\s*\d+\s*)\])?/gu)) {
    const content = match[2] ? match[1] + '-' + match[2] : match[1];
    yield { start: match.index, end: match.index + match[0].length, raw: match[0], numbers: citationNumbers(content) };
  }
}

// Locate the entire citation before splitting runs. Preserve explicit scripts and other formatting.
export function superscriptCitations(items) {
  const text = items.map((r) => r.text ?? '\uFFFC').join('');
  const ranges = [...numericBrackets(text)].filter((range) => range.numbers);
  if (!ranges.length) return items;
  let offset = 0, index = 0;
  return items.flatMap((run) => {
    const start = offset;
    offset += run.text?.length ?? 1;
    if (!run.text || run.script) return [run];
    const parts = [];
    let cursor = start;
    while (index < ranges.length && ranges[index].start < offset) {
      const range = ranges[index];
      if (range.start > cursor) parts.push({ ...run, text: text.slice(cursor, range.start) });
      const end = Math.min(range.end, offset);
      if (end > cursor) {
        parts.push({ ...run, text: text.slice(Math.max(cursor, range.start), end), script: 'superscript' });
        cursor = end;
      }
      if (range.end > offset) break;
      index++;
    }
    if (cursor < offset) parts.push({ ...run, text: text.slice(cursor, offset) });
    return parts;
  });
}
