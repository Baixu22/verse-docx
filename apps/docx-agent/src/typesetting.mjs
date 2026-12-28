import { posix } from 'node:path';
import { acceptanceResult } from './acceptance-evidence.mjs';
import { attr, child, children, descendants, textOf } from './package-evidence.mjs';

const value = (node, name) => attr(child(node, name), 'val');
const on = (node) => Boolean(node && !['false', 'off', '0'].includes(attr(node, 'val')));
const number = (v) => v === undefined ? undefined : Number(v);
const text = (node) => descendants(node, 't').map(textOf).join('');
function result(rule, rows) {
  const status = rows.some((r) => r.different.length) ? 'failed'
    : !rows.length || rows.some((r) => r.missing.length) ? 'unknown' : 'passed';
  return acceptanceResult(rule, status, 'Checked stored OOXML properties and inheritance.', { rows });
}
function compare(id, expected, actual, sources) {
  const missing = [], different = [];
  for (const [key, target] of Object.entries(expected)) {
    if (actual[key] == null || Number.isNaN(actual[key])) missing.push(key);
    else if (key === 'alignment' ? alignment(actual[key]) !== alignment(target) : actual[key] !== target) different.push(key);
  }
  return { id, actual, sources, missing, different };
}

const alignment = (value) => value === 'justify' ? 'both' : value;
function storyAlignment(root, pkg) {
  const styles = children(pkg.parts.get('word/styles.xml'), 'style');
  const lines = descendants(root, 'p');
  const pageLines = lines.filter((p) => [...descendants(p, 'instrText').map(textOf),
    ...descendants(p, 'fldSimple').map((f) => attr(f, 'instr'))].some((code) => /^\s*PAGE\b/iu.test(code)));
  const values = new Set((pageLines.length ? pageLines : lines.filter((p) => text(p).trim())).map((p) => {
    let props = child(p, 'pPr'), id = value(props, 'pStyle');
    const seen = new Set();
    while (id && !seen.has(id) && !value(props, 'jc')) {
      seen.add(id);
      const style = styles.find((s) => attr(s, 'styleId') === id);
      props = child(style, 'pPr');
      id = value(style, 'basedOn');
    }
    return value(props, 'jc');
  }));
  return values.size > 1 ? 'mixed' : [...values][0];
}

export function runningStories(pkg) {
  const rels = children(pkg.parts.get('word/_rels/document.xml.rels'), 'Relationship');
  const evenOdd = on(child(pkg.parts.get('word/settings.xml'), 'evenAndOddHeaders'));
  const previous = new Map();
  const body = child(pkg.parts.get('word/document.xml'), 'body');
  const sections = [...descendants(body, 'p').map((p) => child(child(p, 'pPr'), 'sectPr')).filter(Boolean), ...children(body, 'sectPr')];
  return sections.map((section, index) => {
    const first = on(child(section, 'titlePg'));
    const pg = child(section, 'pgNumType');
    const margins = child(section, 'pgMar');
    const base = { index, first, evenOdd, restart: attr(pg, 'start') !== undefined, start: number(attr(pg, 'start')),
      format: attr(pg, 'fmt') ?? 'decimal', headerTwips: number(attr(margins, 'header')), footerTwips: number(attr(margins, 'footer')),
      gutterTwips: number(attr(margins, 'gutter')) };
    const stories = {};
    for (const area of ['header', 'footer']) for (const variant of ['first', 'default', 'even']) {
      const key = area + ':' + variant;
      const ref = children(section, area + 'Reference').find((r) => attr(r, 'type') === variant);
      const linked = !ref && index > 0;
      const id = attr(ref, 'id');
      const relation = id && rels.find((r) => attr(r, 'Id') === id && attr(r, 'Type')?.endsWith('/' + area) && attr(r, 'TargetMode') !== 'External');
      const target = attr(relation, 'Target');
      const path = target && posix.resolve('/word', target).slice(1);
      const root = pkg.parts.get(path);
      const own = ref ? { path, owner: index, alignment: root && storyAlignment(root, pkg), text: root && text(root), pageField: root && [
        ...descendants(root, 'instrText').map(textOf), ...descendants(root, 'fldSimple').map((n) => attr(n, 'instr')),
      ].some((code) => /^\s*PAGE\b/iu.test(code)), missingRelation: !relation, missingPart: Boolean(relation) && !root } : previous.get(key) ?? { text: '', pageField: false };
      previous.set(key, own);
      stories[key] = { ...own, linked, linkMode: ref ? 'own' : index ? 'linked' : 'inherited-default', active: variant === 'first' ? first : variant === 'even' ? evenOdd : true };
    }
    return { ...base, stories };
  });
}

export function checkRunning(rule, pkg) {
  if (!pkg || pkg.missing.length) return result(rule, []);
  const sections = runningStories(pkg);
  return result(rule, rule.args.items.map(({ sectionIndex, area, variant, linkMode: expectedMode, ...expected }) => {
    const section = sections[sectionIndex];
    const key = area + ':' + variant;
    const { stories, ...base } = section ?? {};
    const actual = { ...base, ...stories?.[key] };
    if (actual.linked && actual.owner === undefined) actual.missing = true;
    if (expectedMode !== undefined) expected.linkMode = expectedMode;
    const row = compare(sectionIndex + ':' + key, expected, actual);
    if (actual.missingRelation) row.missing.push('relationship');
    if (actual.missingPart) row.missing.push('part');
    return row;
  }));
}

function themeFonts(pkg) {
  const rels = children(pkg.parts.get('word/_rels/document.xml.rels'), 'Relationship');
  const rel = rels.find((r) => attr(r, 'Type')?.endsWith('/theme'));
  const target = attr(rel, 'Target');
  const theme = pkg.parts.get(target ? posix.resolve('/word', target).slice(1) : 'word/theme/theme1.xml');
  const scheme = descendants(theme, 'fontScheme')[0];
  const lang = attr(child(pkg.parts.get('word/settings.xml'), 'themeFontLang'), 'eastAsia');
  const script = /^zh-(?:TW|HK|MO|Hant)/iu.test(lang) ? 'Hant' : /^zh/iu.test(lang) ? 'Hans'
    : /^ja/iu.test(lang) ? 'Jpan' : /^ko/iu.test(lang) ? 'Hang' : undefined;
  return (name) => {
    const match = /^(major|minor)(Ascii|HAnsi|EastAsia|Bidi)$/u.exec(name);
    if (!match || attr(rel, 'TargetMode') === 'External') return;
    const group = child(scheme, match[1] + 'Font');
    const family = match[2] === 'EastAsia' ? 'ea' : match[2] === 'Bidi' ? 'cs' : 'latin';
    return attr(child(group, family), 'typeface') || (family === 'ea' && script
      ? attr(children(group, 'font').find((n) => attr(n, 'script') === script), 'typeface') : undefined);
  };
}

function typographyFix(nodeId, changed, expected, content, actual) {
  if (!nodeId) return;
  const args = { blockId: nodeId };
  const faces = changed.filter((key) => ['ascii', 'eastAsia', 'hAnsi'].includes(key));
  const inline = {};
  if (faces.length) inline.rFonts = Object.fromEntries(faces.map((key) => [key, expected[key]]));
  if (changed.includes('bold')) inline.bold = expected.bold;
  if (changed.includes('fontSizePt')) inline.fontSize = expected.fontSizePt;
  if (Object.keys(inline).length)
    return { op: 'format.apply', anchor: { blockId: nodeId, text: content }, args: { inline } };
  const indent = changed.filter((k) => k === 'left' || k === 'firstLine');
  if (indent.length) return { op: 'format.paragraph.setIndentation',
    args: { ...args, ...Object.fromEntries(indent.map((k) => [k, expected[k]])) } };
  if (changed.includes('alignment') && ['left', 'right', 'center', 'both', 'justify'].includes(expected.alignment)) return { op: 'format.paragraph.setAlignment',
    args: { ...args, alignment: expected.alignment === 'both' ? 'justify' : expected.alignment } };
  const spacing = changed.filter((key) => key === 'before' || key === 'after');
  if (spacing.length) return { op: 'format.paragraph.setSpacing',
    args: { ...args, ...Object.fromEntries(spacing.map((k) => [k, expected[k]])) } };
  const lineRule = expected.lineRule ?? actual.lineRule;
  const line = expected.line ?? actual.line;
  if (changed.some((k) => k === 'line' || k === 'lineRule') && line && lineRule)
    return { op: 'format.paragraph.setSpacing', args: { ...args, line, lineRule } };
}

export function checkTypography(rule, pkg, sample) {
  if (!pkg || pkg.missing.length) return result(rule, []);
  const styles = pkg.parts.get('word/styles.xml');
  const resolveFont = themeFonts(pkg);
  const { text: needle, styleId, nodeIds, match = 'equals' } = rule.args;
  const pending = new Set(nodeIds);
  const definitions = children(styles, 'style');
  const defaults = child(styles, 'docDefaults');
  const rows = [];
  for (const [index, p] of descendants(pkg.parts.get('word/document.xml'), 'p').entries()) {
    if (sample && sample !== p) continue;
    const nodeId = attr(p, 'paraId');
    if (nodeIds && !nodeIds.includes(nodeId)) continue;
    const subject = text(p).trim();
    if (needle && !(match === 'equals' ? subject === needle.trim() : subject[match](needle.trim()))) continue;
    const pPr = child(p, 'pPr');
    const style = value(pPr, 'pStyle') ?? attr(definitions.find((s) => attr(s, 'type') === 'paragraph' && attr(s, 'default') === '1'), 'styleId');
    if (styleId && style !== styleId) continue;
    pending.delete(nodeId);
    const actual = {}, sources = {}, unresolved = [];
    const assign = (name, val, origin) => {
      if (val !== undefined) { actual[name] = val; sources[name] = origin; }
    };
    const apply = (props, origin, run) => {
      if (run) {
        const bold = child(props, 'b');
        if (bold && ['direct', 'defaults'].includes(origin)) assign('bold', on(bold), origin);
        else if (on(bold)) assign('bold', !actual.bold, origin);
        const size = number(value(props, 'sz'));
        if (size !== undefined) assign('fontSizePt', size / 2, origin);
        const fonts = child(props, 'rFonts');
        for (const script of ['eastAsia', 'ascii', 'hAnsi']) {
          assign(script, attr(fonts, script), origin);
          const theme = attr(fonts, script + 'Theme');
          if (theme) {
            delete actual[script];
            delete sources[script];
            assign(script, resolveFont(theme), origin + ':' + theme);
          }
        }
      } else {
        const spacing = child(props, 'spacing'), ind = child(props, 'ind');
        assign('alignment', value(props, 'jc'), origin);
        for (const edge of ['before', 'after']) assign(edge, number(attr(spacing, edge)), origin);
        assign('line', number(attr(spacing, 'line')), origin);
        assign('lineRule', attr(spacing, 'lineRule'), origin);
        if (attr(ind, 'hanging') != null || attr(ind, 'hangingChars') != null) { delete actual.firstLine; delete actual.firstLineChars; }
        for (const prop of ['firstLine', 'firstLineChars', 'left']) assign(prop, number(attr(ind, prop)), origin);
      }
    };
    const inherit = (id, seen = new Set(), runOnly = false) => {
      if (!id) return;
      const s = definitions.find((row) => attr(row, 'styleId') === id);
      if (!s || seen.has(id)) { unresolved.push(id); return; }
      seen.add(id);
      inherit(value(s, 'basedOn'), seen, runOnly);
      if (!runOnly) apply(child(s, 'pPr'), id, false);
      apply(child(s, 'rPr'), id, true);
    };
    apply(child(child(defaults, 'pPrDefault'), 'pPr'), 'defaults', false);
    apply(child(child(defaults, 'rPrDefault'), 'rPr'), 'defaults', true);
    inherit(style);
    apply(pPr, 'direct', false);
    if (actual.line != null && !actual.lineRule) assign('lineRule', 'auto', 'default');
    if (actual.firstLineChars != null) {
      delete actual.firstLine;
      delete sources.firstLine;
    }
    const base = { ...actual }, origins = { ...sources }, paragraphGaps = [...unresolved];
    const start = rows.length;
    for (const [i, run] of descendants(p, 'r').entries()) {
      if (run.name === 'm:r') continue;
      const content = text(run);
      if (!content.trim()) continue;
      for (const key of Object.keys(actual)) delete actual[key];
      for (const key of Object.keys(sources)) delete sources[key];
      unresolved.splice(0, unresolved.length, ...paragraphGaps);
      Object.assign(actual, base); Object.assign(sources, origins);
      const pr = child(run, 'rPr');
      inherit(value(pr, 'rStyle'), new Set(), true);
      apply(pr, 'direct', true);
      if (rule.args.properties?.bold !== undefined && actual.bold === undefined) assign('bold', false, 'default');
      const expected = sample ? { ...actual } : { ...rule.args.properties };
      if (!/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u.test(content)) delete expected.eastAsia;
      if (!/[\x21-\x7e]/u.test(content)) delete expected.ascii;
      if (!/[\u00C0-\u024F]/u.test(content)) delete expected.hAnsi;
      const row = compare(index + ':' + i, expected, { ...actual }, { ...sources });
      if (sample) row.run = run;
      const skipped = Object.keys(sample ? actual : rule.args.properties).filter((k) => !(k in expected));
      if (skipped.length) row.notApplicable = skipped;
      if (nodeId) row.nodeId = nodeId;
      if (row.different.length) {
        row.expected = expected;
        row.suggestedFix = typographyFix(nodeId, row.different, expected, content, actual);
      }
      if (unresolved.length && Object.keys(expected).length) row.missing.push('style:' + unresolved.join(','));
      rows.push(row);
    }
    if (rows.length === start) rows.push({ id: index, nodeId, missing: ['textRun'], different: [] });
  }
  for (const nodeId of pending) rows.push({ nodeId, missing: ['paragraph'], different: [] });
  const checked = result(rule, rows);
  if (!rows.length) checked.evidence.reason = 'no matching paragraphs';
  return checked;
}

export function checkEquations(rule, pkg) {
  if (!pkg || pkg.missing.length) return result(rule, []);
  const body = child(pkg.parts.get('word/document.xml'), 'body');
  if (!body) return result(rule, []);
  const { min, max, requireNumbered, numberPattern, alignment } = rule.args;
  const pattern = new RegExp(numberPattern ?? '^(?:[(]\\s*\\d+(?:[-.]\\d+)*\\s*[)]|（\\s*\\d+(?:[-.]\\d+)*\\s*）)$', 'u');
  const rows = [];
  let paragraphIndex = 0;
  const isParagraph = (node) => node?.name?.split(':').at(-1) === 'p';
  function scan(container) {
    const siblings = children(container);
    for (const [i, paragraph] of siblings.entries()) {
      if (!isParagraph(paragraph)) {
        scan(paragraph);
        continue;
      }
      const index = paragraphIndex++;
      const objects = descendants(paragraph, 'oMath');
      if (!objects.length) continue;
      // 编号必须来自普通文本，排除公式内部的 (1) 等因子及下一单元格的数字。
      const same = children(paragraph, 'r').map(text).join('').trim();
      const next = siblings[i + 1];
      const adjacent = isParagraph(next) && !descendants(next, 'oMath').length ? text(next).trim() : '';
      const label = pattern.exec(same)?.[0] || pattern.exec(adjacent)?.[0];
      const actual = { index, mathCount: objects.length, text: text(paragraph), alignment: value(child(paragraph, 'pPr'), 'jc') };
      for (const [ordinal, object] of objects.entries()) {
        const mathText = text(object);
        const missing = mathText.trim() ? [] : ['mathText'];
        const different = [];
        if (requireNumbered && !label) different.push('number');
        else if (requireNumbered && objects.length > 1) missing.push('number');
        if (alignment !== undefined && actual.alignment !== alignment) different.push('alignment');
        const id = objects.length === 1 ? index : index + ':' + ordinal;
        const nodeId = attr(paragraph, 'paraId');
        const suggestedFix = nodeId && different.includes('alignment') ? {
          op: 'format.paragraph.setAlignment', args: { blockId: nodeId, alignment },
        } : undefined;
        rows.push({ id, actual: { ...actual, mathText }, missing, different, ...(nodeId && { nodeId }),
          ...(suggestedFix && { suggestedFix }), ...(label && objects.length === 1 && { number: label }) });
      }
    }
  }
  scan(body);
  const count = rows.length;
  if (count < (min ?? 0) || (max !== undefined && count > max))
    rows.push({ id: 'count', actual: count, expected: { min, max }, missing: [], different: ['count'] });
  if (!rows.length && (requireNumbered || alignment !== undefined))
    rows.push({ id: 'equation', actual: count, missing: [], different: ['equation'] });
  const checked = result(rule, rows);
  checked.evidence.count = count;
  return checked;
}
