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
    else if (actual[key] !== target) different.push(key);
  }
  return { id, actual, sources, missing, different };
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
      const own = ref ? { path, owner: index, text: root && text(root), pageField: root && [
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

export function checkTypography(rule, pkg) {
  if (!pkg || pkg.missing.length) return result(rule, []);
  const styles = pkg.parts.get('word/styles.xml');
  const definitions = children(styles, 'style');
  const defaults = child(styles, 'docDefaults');
  const rows = [];
  for (const [index, p] of descendants(pkg.parts.get('word/document.xml'), 'p').entries()) {
    if (!text(p).includes(rule.args.text)) continue;
    const pPr = child(p, 'pPr');
    const style = value(pPr, 'pStyle') ?? attr(definitions.find((s) => attr(s, 'type') === 'paragraph' && attr(s, 'default') === '1'), 'styleId');
    const actual = {}, sources = {}, unresolved = [];
    const assign = (name, val, origin) => {
      if (val !== undefined) { actual[name] = val; sources[name] = origin; }
    };
    const apply = (props, origin, run) => {
      if (run) {
        const fonts = child(props, 'rFonts');
        for (const script of ['eastAsia', 'ascii', 'hAnsi']) {
          assign(script, attr(fonts, script), origin);
          if (attr(fonts, script + 'Theme')) delete actual[script];
        }
      } else {
        const spacing = child(props, 'spacing'), ind = child(props, 'ind');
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
    if (actual.firstLineChars != null) delete actual.firstLine;
    const base = { ...actual }, origins = { ...sources }, paragraphGaps = [...unresolved];
    const seen = new Set();
    for (const [i, run] of descendants(p, 'r').entries()) {
      const content = text(run);
      if (!content.trim()) continue;
      for (const key of Object.keys(actual)) delete actual[key];
      for (const key of Object.keys(sources)) delete sources[key];
      unresolved.splice(0, unresolved.length, ...paragraphGaps);
      Object.assign(actual, base); Object.assign(sources, origins);
      const pr = child(run, 'rPr');
      inherit(value(pr, 'rStyle'), new Set(), true);
      apply(pr, 'direct', true);
      const expected = { ...rule.args.properties };
      if (!/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u.test(content)) delete expected.eastAsia;
      if (!/[a-z0-9]/iu.test(content)) delete expected.ascii;
      if (!/[\u00C0-\u024F]/u.test(content)) delete expected.hAnsi;
      Object.keys(expected).forEach((k) => seen.add(k));
      const row = compare(index + ':' + i, expected, { ...actual }, { ...sources });
      if (unresolved.length) row.missing.push('style:' + unresolved.join(','));
      rows.push(row);
    }
    for (const key of Object.keys(rule.args.properties)) if (!seen.has(key)) rows.push({ id: index, missing: [key], different: [] });
  }
  return result(rule, rows);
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
        rows.push({ id, actual: { ...actual, mathText }, missing, different, ...(label && objects.length === 1 && { number: label }) });
      }
    }
  }
  scan(body);
  const count = rows.length;
  if (count < (min ?? 0) || (max !== undefined && count > max))
    rows.push({ id: 'count', actual: count, expected: { min, max }, missing: [], different: ['count'] });
  if (!rows.length && (requireNumbered || alignment !== undefined))
    rows.push({ id: 'equation', actual: count, missing: [], different: ['equation'] });
  return result(rule, rows);
}
