import { citationNumbers, numericBrackets } from './citation-text.mjs';
import { attr, child, children, descendants, textOf } from './package-evidence.mjs';
import { acceptanceResult } from './acceptance-evidence.mjs';

function sequence(values, { start = 1, end, contiguous }) {
  const unique = [...new Set(values)].sort((a, b) => a - b);
  const missing = [];
  let cursor = start;
  for (const value of unique) {
    if (value < start || value > (end ?? Infinity)) continue;
    while (cursor < value && missing.length < 100) missing.push(cursor++);
    cursor = value + 1;
  }
  while (cursor <= end && missing.length < 100) missing.push(cursor++);
  const extra = unique.filter((v) => v < start || v > (end ?? Infinity));
  return { values: unique, missing, extra, failed: Boolean(contiguous && (missing.length || extra.length)) };
}

function regions(blocks, heading = '参考文献', headingPattern) {
  const pattern = headingPattern && new RegExp(headingPattern, 'u');
  const at = blocks.findIndex((b) => {
    if (b.tableContext) return false;
    const title = b.text.trim();
    return pattern ? pattern.test(title) : title === heading.trim() || (heading === '参考文献' &&
      /^(?:第?[一二三四五六七八九十百\d]+(?:章|[、.．])\s*|[（(][一二三四五六七八九十百\d]+[）)]\s*|\d+\s+)参考文献$/u.test(title));
  });
  if (at < 0) return { body: blocks, bibliography: [], divided: false };
  const rest = blocks.slice(at + 1);
  const stop = rest.findIndex((b) => b.type === 'heading' || /^(附录|致谢|Acknowledgements)\s*/iu.test(b.text));
  return { body: blocks.slice(0, at), bibliography: stop < 0 ? rest : rest.slice(0, stop), divided: true };
}

export function checkNumbering(rule, blocks) {
  const { scope = 'body', pattern = '\\[(\\d+)\\]', heading } = rule.args;
  const parts = regions(blocks, heading);
  const values = [], unparsed = [];
  for (const row of parts[scope]) {
    for (const match of row.text.matchAll(new RegExp(pattern, 'gu'))) {
      const value = Number(match[1] ?? match[0]);
      if (!match[0] || !Number.isSafeInteger(value)) unparsed.push(row.nodeId);
      else values.push(value);
    }
  }
  const result = sequence(values, rule.args);
  return acceptanceResult(rule, !values.length || unparsed.length ? 'unknown' : result.failed ? 'failed' : 'passed',
    'Checked numbering within the selected region.', { scope, ...result, unparsed, occurrences: values.length });
}

export function checkCaptions(rule, rows, render, images) {
  const checks = rule.args.items.map((item) => {
    const groups = new Map(), captions = [], unparsed = [];
    for (const row of rows) {
      const text = row.text.trimStart();
      if (!text.startsWith(item.prefix) || row.tableContext) continue;
      const label = /^\s*((?:[A-Z]|\d+)(?:\s*[-.]\s*\d+)*)(?=\s|[：:）)]|$)/iu.exec(text.slice(item.prefix.length));
      if (!label || !/\d$/u.test(label[1])) {
        if (/^(?:caption|题注)$/iu.test(row.styleId)) unparsed.push(row.nodeId);
        continue;
      }
      const numberText = label[1].replace(/\s/gu, '');
      const parts = numberText.split(/[-.]/u);
      const value = Number(parts.pop());
      if (!Number.isSafeInteger(value)) { unparsed.push(row.nodeId); continue; }
      const group = parts.join('.');
      if (!groups.has(group)) groups.set(group, []);
      groups.get(group).push(value);
      const match = render?.captions?.find((c) => c.nodeId === row.nodeId && c.numberText === numberText);
      captions.push({ nodeId: row.nodeId, numberText, mapped: Boolean(match), paired: match?.imageCandidates?.length === 1 });
    }
    const sequences = [...groups].map(([group, values]) => ({ group, ...sequence(values, item),
      duplicateOrReversed: values.some((v, i) => i && v <= values[i - 1]) }));
    const failed = sequences.some((s) => s.failed || (item.contiguous && s.duplicateOrReversed)) ||
      (item.requireImages && images < captions.length);
    const unknown = !captions.length || unparsed.length > 0 || captions.some((c) =>
      (render && !c.mapped) || (item.requireImages && render && !c.paired));
    return { prefix: item.prefix, sequences, captions, unparsed, images, status: failed ? 'failed' : unknown ? 'unknown' : 'passed' };
  });
  return acceptanceResult(rule, checks.some((c) => c.status === 'failed') ? 'failed' :
    checks.some((c) => c.status === 'unknown') ? 'unknown' : 'passed', 'Checked caption sequences by chapter.', { checks });
}

const compact = (text) => text.trim().replace(/\s+/gu, ' ');
const citationKey = (match) => match?.[1]?.trim() && match[2]?.trim()
  ? compact(match[1]).toLowerCase() + '|' + match[2].trim().toLowerCase() : undefined;

function compareSources(expected, entries, complete) {
  if (!expected) return;
  if (!complete) return { status: 'unknown', reason: 'Cannot identify every bibliography entry.' };
  const wanted = new Map(expected.map(({ key, text }) => [typeof key === 'string' ? key.toLowerCase() : key, compact(text)]));
  const found = new Set(), mismatches = [];
  for (const { key, text, nodeId } of entries) {
    found.add(key);
    if (!wanted.has(key)) mismatches.push({ key, nodeId, reason: 'unexpected' });
    else if (compact(text) !== wanted.get(key)) mismatches.push({ key, nodeId, reason: 'text' });
  }
  for (const key of wanted.keys()) if (!found.has(key)) mismatches.push({ key, reason: 'absent' });
  return { status: mismatches.length ? 'failed' : 'passed', mismatches, expectedCount: wanted.size };
}

function superscriptReader(pkg) {
  if (!pkg || pkg.missing.length) return () => undefined;
  const styles = pkg.parts.get('word/styles.xml');
  const defs = new Map(children(styles, 'style').map((s) => [attr(s, 'styleId'), s]));
  const value = (pr, name) => attr(child(pr, name), 'val');
  const defaultStyle = [...defs.values()].find((s) => attr(s, 'type') === 'paragraph' && attr(s, 'default') === '1');
  const defaultPr = child(child(child(styles, 'docDefaults'), 'rPrDefault'), 'rPr');
  function inherited(id, seen = new Set()) {
    if (!id) return;
    if (!defs.has(id) || seen.has(id)) return 'unknown';
    seen.add(id);
    const style = defs.get(id);
    return value(child(style, 'rPr'), 'vertAlign') ?? inherited(value(style, 'basedOn'), seen);
  }
  const paragraphs = descendants(pkg.parts.get('word/document.xml'), 'p').map((p) => {
    let text = '';
    const runs = [];
    for (const r of descendants(p, 'r')) {
      const start = text.length;
      text += descendants(r, 't').map(textOf).join('');
      runs.push({ start, end: text.length, props: child(r, 'rPr') });
    }
    return { nodeId: attr(p, 'paraId'), text, runs,
      style: value(child(p, 'pPr'), 'pStyle') ?? attr(defaultStyle, 'styleId') };
  });
  return ({ text, nodeId }, start, end) => {
    const matches = paragraphs.filter((p) => p.text === text);
    const paragraph = matches.find((p) => p.nodeId && p.nodeId === nodeId) ?? (matches.length === 1 && matches[0]);
    if (!paragraph) return;
    const marks = paragraph.runs.filter((r) => r.end > start && r.start < end && r.end > r.start)
      .map(({ props }) => value(props, 'vertAlign') ?? inherited(value(props, 'rStyle')) ??
        inherited(paragraph.style) ?? value(defaultPr, 'vertAlign') ?? 'baseline');
    if (marks.some((v) => v !== 'superscript' && v !== 'unknown')) return false;
    if (marks.length && !marks.includes('unknown')) return true;
  };
}

export function checkCitations(rule, fields, blocks, pkg) {
  const { args } = rule;
  const { body, bibliography, divided } = regions(blocks, args.heading, args.headingPattern);
  const ignored = [], superscript = [];
  const excluded = (args.excludePatterns ?? []).map((pattern) => new RegExp(pattern, 'u'));
  const inspect = args.requireSuperscript && superscriptReader(pkg);
  const citations = [], references = [], entries = [], unparsed = [];
  const gaps = new Set();
  function gap(list, id) {
    unparsed.push(id);
    gaps.add(list);
  }
  const native = fields.filter((f) => ['CITATION', 'BIBLIOGRAPHY'].includes(f.fieldType));
  let mode, patterns;
  if (args.style === 'authorYear') {
    mode = 'authorYear';
    const citation = args.authorYearCitationPattern && new RegExp(args.authorYearCitationPattern, 'giu');
    const entry = new RegExp(args.authorYearEntryPattern ??
      '^\\s*([\\p{L}][\\p{L}\\p{M}\\x27’ -]*?)(?:[,，]\\s*[^()（）]*)?\\s*[(（]((?:19|20)\\d{2}[a-z]?)[)）]', 'iu');
    patterns = { citation: args.authorYearCitationPattern ?? 'surname, year in parentheses',
      entry: args.authorYearEntryPattern ?? 'first-author surname and year in parentheses' };
    if (divided) {
      for (const { text, nodeId } of body) {
        const record = (match) => {
          const key = citationKey(match);
          if (key) citations.push(key);
          else gap(citations, nodeId);
        };
        if (citation) {
          for (const m of text.matchAll(citation)) record(m);
        } else {
          for (const [, group] of text.matchAll(/[(（]([^()（）]*)[)）]/gu)) {
            if (!/[,，].*\d{4}/u.test(group)) continue;
            for (const part of group.split(/[;；]/u))
              record(/^([\p{L}][\p{L}\p{M}'’ -]*?)[,，]\s*((?:19|20)\d{2}[a-z]?)$/iu.exec(part.trim()));
          }
        }
      }
      for (const { text, nodeId } of bibliography) {
        if (!text.trim()) continue;
        const key = citationKey(entry.exec(text));
        if (!key) gap(references, nodeId);
        else {
          references.push(key);
          entries.push({ key, text, nodeId });
        }
      }
    }
  } else {
    const target = new RegExp(args.targetPattern ?? '^_RefCit\\d+$', 'iu');
    const seq = new RegExp(args.bibliographyPattern ?? '^SEQ\\s+Ref\\b', 'iu');
    const add = (list, text, id) => {
      const parsed = citationNumbers(text);
      if (parsed && (list !== references || parsed.length === 1)) list.push(...parsed);
      else gap(list, id);
    };
    for (const f of fields) {
      const list = f.fieldType === 'REF' && target.test(f.target) ? citations : seq.test(f.instruction.trim()) ? references : undefined;
      if (!list) continue;
      if (!f.complete) gap(list, f.id);
      else add(list, /^\[(.*)\]$/u.exec(f.cached)?.[1] ?? f.cached ?? '', f.id);
    }
    mode = citations.length || references.length || unparsed.length ? 'fields' : native.length ? 'native' : 'text';
    if (mode === 'text' && divided) {
      for (const block of body) {
        const { text, nodeId } = block;
        for (const { start, end, raw, numbers } of numericBrackets(text)) {
          const position = { nodeId, start, end };
          if (!/\d/u.test(raw) || excluded.some((re) => re.test(raw))) {
            ignored.push({ ...position, reason: /\d/u.test(raw) ? 'excluded' : 'non-numeric brackets' });
            continue;
          }
          if (!numbers) { gap(citations, nodeId); continue; }
          citations.push(...numbers);
          if (inspect) {
            const ok = inspect(block, position.start, position.end);
            superscript.push({ ...position, status: ok === undefined ? 'unknown' : ok ? 'passed' : 'failed',
              ...(ok === false && nodeId && { suggestedFix: { op: 'format.apply',
                anchor: { blockId: nodeId, start: position.start, text: text.slice(position.start, position.end) },
                args: { inline: { vertAlign: 'superscript' } } } }) });
          }
        }
        if (/[\[［]\s*\d[^\]］]*$/u.test(text)) gap(citations, nodeId);
      }
      for (const { text, nodeId } of bibliography) {
        if (!text.trim()) continue;
        const match = /^\s*[\[［]\s*(\d+)\s*[\]］]\s*(.*)$/su.exec(text);
        if (!match || !match[2].trim()) gap(references, nodeId);
        else {
          add(references, match[1], nodeId);
          entries.push({ key: Number(match[1]), text: match[2], nodeId });
        }
      }
    }
  }
  if (!divided && mode !== 'fields') return acceptanceResult(rule, 'unknown', 'Bibliography heading not found.',
    { mode, reason: 'bibliography heading not found', nativeFields: native.map((f) => f.id) });
  const citedKeys = new Set(citations), listedKeys = new Set(), duplicates = new Set();
  for (const key of references) {
    if (listedKeys.has(key)) duplicates.add(key);
    listedKeys.add(key);
  }
  const cited = [...citedKeys], listed = [...listedKeys];
  const missingReferences = cited.filter((v) => !listedKeys.has(v));
  const uncitedReferences = listed.filter((v) => !citedKeys.has(v));
  const sources = compareSources(args.sourceEntries, entries,
    divided && !gaps.has(references) && (mode === 'text' || mode === 'authorYear'));
  const incomplete = (args.requireSuperscript && (!superscript.length || superscript.some((s) => s.status === 'unknown'))) ||
    unparsed.length || native.length || !listed.length || !cited.length || sources?.status === 'unknown';
  const failed = superscript.some((s) => s.status === 'failed') || duplicates.size || sources?.status === 'failed' || (!native.length && (
    (missingReferences.length && !gaps.has(references)) ||
    (args.requireAllReferenced !== false && uncitedReferences.length && !gaps.has(citations))));
  return acceptanceResult(rule, failed ? 'failed' : incomplete ? 'unknown' : 'passed', 'Compared citations and bibliography entries.', {
    mode, citationCount: citations.length, bibliographyCount: references.length, cited, listed, missingReferences, uncitedReferences,
    ...(args.requireAllReferenced === false && { requireAllReferenced: false }),
    duplicateReferences: [...duplicates], unparsed, nativeFields: native.map((f) => f.id),
    ...(ignored.length && { ignored, warning: 'Skipped non-citation brackets.' }),
    ...(inspect && { superscript, ...(mode !== 'text' && { reason: 'Superscript requires numeric text ranges.' }) }),
    ...(patterns && { patterns }), ...(sources && { sources }),
  });
}
