import { equalObservation } from './audit.mjs';
import { fail } from './contracts.mjs';

export function acceptanceResult(rule, status, message, evidence) {
  return {
    id: rule.id,
    kind: rule.kind,
    severity: rule.severity,
    status,
    ok: status === 'passed',
    message,
    ...(evidence !== undefined && { evidence }),
  };
}

// A proven violation wins over missing evidence, but missing observations can never prove compliance.
function decide(rule, evidence, failed, unknown = false) {
  const status = failed ? 'failed' : unknown ? 'unknown' : 'passed';
  const reason = status === 'unknown' ? 'has incomplete evidence' : status;
  return acceptanceResult(rule, status, rule.kind + ' ' + reason + '.', evidence);
}

function occurrences(value, literal, regex) {
  let count = 0;
  if (regex) {
    for (const match of value.matchAll(regex)) {
      if (!match[0]) fail('EMPTY_MATCH', 'Occurrence patterns must consume text.');
      count++;
    }
  } else {
    for (let at = value.indexOf(literal); at !== -1; at = value.indexOf(literal, at + literal.length)) count++;
  }
  return count;
}

export function checkText(rule, blocks, coverage) {
  const { args } = rule;
  const checks = (args.patterns ?? args.items).map((entry) => {
    const { text, regex, unit = 'occurrences', min = 1, max } = typeof entry === 'string' ? { text: entry } : entry;
    const matcher = regex && new RegExp(text, 'gu');
    const nodes = [];
    let count = 0;
    for (const block of blocks) {
      const n = occurrences(block.text, text, matcher);
      if (!n) continue;
      count += unit === 'blocks' ? 1 : n;
      if (nodes.length < 5) nodes.push(block.nodeId);
    }
    return { text, unit, count, min, max, ok: count >= min && (max === undefined || count <= max), nodes };
  });
  // An exclusion without an explicit projection cannot safely imply headers, footers or other stories.
  const incomplete = (args.scope === 'document' && (!coverage || coverage.missing.length > 0)) || (!args.scope && checks.some((item) => item.max === 0));
  const failed = checks.some((item) => incomplete ? item.max !== undefined && item.count > item.max : !item.ok);
  return decide(rule, {
    scope: coverage ? 'document' : 'sdk.extract', coversAllStories: Boolean(coverage && !args.regions && !incomplete), coverage, blockCount: blocks.length, checks,
    ...(incomplete && { code: 'INCOMPLETE_SCOPE' }),
  }, failed, incomplete);
}

export function checkOutline(rule, outline) {
  const { args } = rule;
  const order = args.order ?? (args.exactOrder ? 'exact' : 'any');
  const items = args.items ?? args.required;
  if (!Array.isArray(outline) || outline.some((h) => typeof h.text !== 'string') ||
      (items.some((item) => item.level !== undefined) && outline.some((h) => !Number.isInteger(h.level))))
    fail('INCOMPLETE_OUTLINE', 'SDK outline or required heading properties unavailable.');
  const checks = items.map((entry, index) => {
    const { text, level } = typeof entry === 'string' ? { text: entry } : entry;
    const positions = [];
    outline.forEach((h, i) => {
      if (h.text === text && (level === undefined || h.level === level)) positions.push(i);
    });
    return { index, text, level, positions, found: positions.length > 0 };
  });
  // Reserve level-specific matches before more general ones in an unordered check.
  const priority = order === 'any' ? [...checks].sort((a, b) =>
    Number(a.level === undefined) - Number(b.level === undefined)) : checks;
  const used = new Set();
  let cursor = -1;
  for (const check of priority) {
    const position = check.positions.find((i) => order === 'exact' ? i === check.index :
      order === 'subsequence' ? i > cursor : !used.has(i));
    if (position === undefined) continue;
    check.matchedIndex = position;
    used.add(position);
    cursor = position;
  }
  const orderOk = used.size === items.length && (order !== 'exact' || outline.length === items.length);
  return decide(rule, { checks, order, exactOrder: order === 'exact', orderOk, headingCount: outline.length }, !orderOk);
}

function dateCell(cell) {
  const match = /^\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日\s*$/u.exec(cell.text);
  if (!match) return;
  const [, year, month, day] = match.map(Number);
  const value = new Date(0);
  value.setUTCFullYear(year, month - 1, day);
  if (!year || value.getUTCFullYear() !== year || value.getUTCMonth() + 1 !== month || value.getUTCDate() !== day)
    return { reason: 'INVALID_DATE' };
  return { date: value.toISOString().slice(0, 10) };
}

export function checkDates(rule, table, grouped) {
  const { tableOrdinal, column, startRow = 0, endRow = table.rows - 1 } = rule.args;
  const rows = [], invalid = [], violations = [];
  for (const { row, cells } of grouped) {
    if (row < startRow || row > endRow) continue;
    const candidates = cells.filter((cell) => column === undefined || column === cell.column);
    const dates = candidates.map(dateCell).filter(Boolean);
    if (dates.length !== 1 || dates[0].reason) {
      const reason = !dates.length ? 'UNPARSED_DATE' : dates.length > 1 ? 'AMBIGUOUS_DATE' : dates[0].reason;
      invalid.push({ row, reason });
      continue;
    }
    const { date } = dates[0];
    if (rows.length && date < rows.at(-1).date) violations.push(row);
    rows.push({ row, date });
  }
  const rowCount = rows.length + invalid.length;
  const complete = rowCount > 0 && rowCount === endRow - startRow + 1;
  return decide(rule, {
    tableOrdinal, column, startRow, endRow, rowCount, complete, rows, invalid, violations,
  }, !complete || invalid.length || violations.length);
}

function compareProperties(value, properties = {}) {
  const missing = [], different = [];
  for (const [path, expected] of Object.entries(properties)) {
    const actual = path.split('.').reduce((object, key) =>
      object != null && Object.hasOwn(object, key) ? object[key] : undefined, value);
    if (actual === undefined || (actual === null && expected !== null)) missing.push(path);
    else if (!equalObservation(actual, expected)) different.push(path);
  }
  return { missing, different };
}

export function matchesProperties(row, where) {
  const { missing, different } = compareProperties(row, where);
  return !missing.length && !different.length;
}

function checkParagraphs(rows, entry) {
  const { text, regex, match, type, styleId, where, properties, min = 1, max } = typeof entry === 'string' ? { text: entry } : entry;
  const matcher = regex && new RegExp(text, 'u');
  const nodes = [], mismatches = [], missing = [];
  let count = 0, uncertain = 0;
  for (const row of rows) {
    if (type && type !== row.type || styleId && styleId !== row.styleId) continue;
    if (text && !(matcher ? matcher.test(row.text) : !match ? row.text.includes(text)
      : match === 'equals' ? row.text.trim() === text.trim() : row.text.trim()[match](text.trim()))) continue;
    const filter = compareProperties(row, where);
    if (filter.different.length) continue;
    if (filter.missing.length) {
      uncertain++;
      missing.push({ nodeId: row.nodeId, source: 'where', paths: filter.missing });
      continue;
    }
    count++;
    if (nodes.length < 10) nodes.push(row.nodeId);
    const assertion = compareProperties(row, properties);
    if (assertion.missing.length)
      missing.push({ nodeId: row.nodeId, source: 'properties', paths: assertion.missing });
    if (assertion.different.length)
      mismatches.push({ nodeId: row.nodeId, text: row.text.slice(0, 160), paths: assertion.different });
  }
  const failed = count + uncertain < min || (max !== undefined && count > max) || mismatches.length > 0;
  return { text, type, styleId, count, min, max, mismatches, missing, uncertain, failed, ok: !failed && !missing.length, nodes };
}

export function checkParagraphFormat(rule, rows) {
  const checks = rule.args.items.map((entry) => checkParagraphs(rows, entry));
  return decide(rule, { checks }, checks.some((item) => item.failed), checks.some((item) => item.missing.length));
}

// DOCX lengths are quantized to 1/1440 inch. This is not a user-defined layout allowance.
const toleranceInches = 0.5 / 1440;

function checkSectionProperty(sections, group, expected) {
  const section = sections.find((s) => s.index === expected.sectionIndex);
  const actual = section?.[group] ?? {};
  const missing = [], different = [];
  for (const [key, value] of Object.entries(expected)) {
    if (key === 'sectionIndex') continue;
    const length = group === 'margins' || group === 'pageSetup' || key === 'gap';
    if (typeof actual[key] !== typeof value || (typeof value === 'number' && !Number.isFinite(actual[key])) ||
        section?.missing?.includes(group + '.' + key)) missing.push(key);
    else if (!equalObservation(actual[key], value, length ? toleranceInches : undefined)) different.push(key);
  }
  const failed = !section || different.length > 0;
  return { sectionIndex: expected.sectionIndex, found: Boolean(section), actual, expected, missing, different, failed, ok: !failed && !missing.length };
}

export function checkSections(rule, sections) {
  const { sectionIndex, requireValidGeometry = true, minSections, maxSections, margins = [], columns = [] } = rule.args;
  const selected = sections.filter((s) => sectionIndex === undefined || sectionIndex === s.index);
  const incomplete = requireValidGeometry && selected.some((s) => s.missing.some((path) => !path.startsWith('columns.')));
  const invalid = requireValidGeometry && selected.some((s) => !s.geometry.valid &&
    !s.missing.some((path) => path.startsWith('pageSetup.')));
  const geometryOk = !incomplete && !invalid;
  const countOk = (minSections === undefined || selected.length >= minSections) &&
    (maxSections === undefined || selected.length <= maxSections);
  const marginChecks = margins.map((expected) => checkSectionProperty(selected, 'margins', expected));
  const columnChecks = columns.map((expected) => checkSectionProperty(selected, 'columns', expected));
  const { pageWidth, pageHeight } = rule.args;
  const pageChecks = pageWidth == null && pageHeight == null ? [] : selected.map(({ index }) =>
    checkSectionProperty(selected, 'pageSetup', { sectionIndex: index,
      ...(pageWidth && { width: pageWidth }), ...(pageHeight && { height: pageHeight }) }));
  const checks = [...marginChecks, ...columnChecks, ...pageChecks];
  const failed = !countOk || invalid || checks.some((item) => item.failed) || (sectionIndex !== undefined && !selected.length);
  return decide(rule, {
    sectionCount: selected.length, countOk, geometryOk, toleranceInches, marginChecks, columnChecks, pageChecks, sections: selected,
  }, failed, !selected.length || incomplete || checks.some((item) => item.missing.length));
}
