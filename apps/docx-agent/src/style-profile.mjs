import xml from 'xml-js';
import { attr, child, children, descendants, textOf } from './package-evidence.mjs';
import { checkTypography } from './typesetting.mjs';
import { acceptanceRules } from './acceptance-contracts.mjs';
import { formatProfile } from './compose-contracts.mjs';

const serialize = (node) => node && xml.js2xml({ elements: [node] });
const content = (p) => descendants(p, 't').map(textOf).join('').trim();
const styleId = (p) => attr(child(child(p, 'pPr'), 'pStyle'), 'val');

function sampleFormat(pkg, name, selector) {
  const body = child(pkg.parts.get('word/document.xml'), 'body');
  const table = selector.tableOrdinal != null && descendants(body, 'tbl')[selector.tableOrdinal];
  if (selector.tableOrdinal != null && !table) throw new Error('Table not found for ' + name);
  const matches = descendants(table || body, 'p').filter((p) =>
    (!selector.text || content(p) === selector.text.trim()) &&
    (!selector.nodeId || attr(p, 'paraId') === selector.nodeId) &&
    (!selector.styleId || styleId(p) === selector.styleId));
  if (!table && matches.length > 1 && selector.occurrence == null)
    throw new Error('Ambiguous sample ' + name + '. Provide zero-based occurrence or nodeId.');
  const p = matches[selector.occurrence ?? 0];
  if (!p) throw new Error('Paragraph not found for ' + name);
  const rows = checkTypography({ kind: 'typography', args: { properties: {} } }, pkg, p).evidence.rows;
  const selected = rows[selector.runIndex ?? 0];
  if (!selected?.run) throw new Error('Missing text run for ' + name);
  const pPr = child(p, 'pPr');
  const format = formatProfile.parse({
    ...(pPr && { pPr: serialize({ ...pPr, elements: children(pPr).filter((n) => n.name !== 'w:sectPr') }) }),
    rPr: serialize(child(selected.run, 'rPr')), tblPr: serialize(child(table, 'tblPr')),
  });
  const properties = { ...selected.actual };
  for (const key of ['ascii', 'eastAsia', 'hAnsi']) if (selected.notApplicable?.includes(key)) delete properties[key];
  return { formatProfile: format, properties, styleId: styleId(p), text: content(p), nodeId: attr(p, 'paraId'),
    ...(table && { tableOrdinal: selector.tableOrdinal }) };
}

export function extractStyleProfile(pkg, { samples }) {
  if (!pkg || pkg.missing.length) throw new Error('A complete saved DOCX is required to extract a style profile.');
  const body = child(pkg.parts.get('word/document.xml'), 'body');
  const sections = descendants(body, 'sectPr').map((section, sectionIndex) => {
    const pgMar = child(section, 'pgMar');
    const margins = {};
    for (const key of ['top', 'right', 'bottom', 'left', 'gutter']) {
      const twips = attr(pgMar, key);
      if (twips !== undefined) margins[key] = Number(twips) / 1440;
    }
    return { sectionIndex, sectPr: serialize(section), margins };
  });
  const relationships = children(pkg.parts.get('word/_rels/document.xml.rels'), 'Relationship')
    .filter((r) => /\/(?:header|footer)$/u.test(attr(r, 'Type'))).map((r) => r.attributes);
  return { formatVersion: 1, sourceSha256: pkg.sourceSha256, sections, relationships,
    styles: serialize(pkg.parts.get('word/styles.xml')),
    samples: Object.fromEntries(Object.entries(samples).map(([name, s]) => [name, sampleFormat(pkg, name, s)])) };
}

export function profileToRules({ profile, includeKinds = ['typography', 'sectionGeometry'], sectionMode = 'all', targets = {} }) {
  if (profile?.formatVersion !== 1 || !/^[a-f0-9]{64}$/u.test(profile.sourceSha256))
    throw new Error('Expected a versioned verse.extractStyleProfile result.');
  const rules = [];
  for (const name of Object.keys(targets)) if (!Object.hasOwn(profile.samples, name))
    throw new Error('Unknown profile sample ' + name);
  if (includeKinds.includes('typography')) {
    for (const [name, sample] of Object.entries(profile.samples)) {
      if (sample.tableOrdinal != null && !Object.hasOwn(targets, name)) continue;
      const target = Object.hasOwn(targets, name) ? targets[name] : { text: sample.text };
      if (!Object.keys(sample.properties).length) throw new Error('No verifiable properties for ' + name);
      rules.push({ id: 'typography-' + name, kind: 'typography', args: { ...target, properties: sample.properties } });
    }
  }
  if (includeKinds.includes('sectionGeometry')) {
    const template = sectionMode === 'template';
    const sections = template ? profile.sections.slice(-1) : profile.sections;
    const margins = sections.filter((s) => Object.keys(s.margins).length)
      .map(({ sectionIndex, margins }) => ({ sectionIndex: template ? 0 : sectionIndex, ...margins }));
    if (margins.length) rules.push({ id: 'section-margins', kind: 'sectionGeometry', args: { margins } });
  }
  return { sourceSha256: profile.sourceSha256, rules: acceptanceRules.parse(rules) };
}
