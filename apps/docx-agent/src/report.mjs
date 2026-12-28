import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const rowGroups = [
  'rows', 'checks', 'marginChecks', 'columnChecks', 'pageChecks', 'itemChecks', 'superscript',
  'images', 'sections', 'patternChecks', 'entries', 'fields',
];

function problemRow(row) {
  if (!row) return false;
  return row.failed === true || (row.positions && row.matchedIndex === undefined) || row.ok === false ||
    row.status === 'failed' || row.status === 'unknown' || row.geometry?.valid === false ||
    (row.geometryStatus && row.geometryStatus !== 'valid') || row.overflowEstimate === true ||
    row.missing === true || row.missing?.length > 0 || row.different?.length > 0 ||
    row.mismatches?.length > 0 || row.found === false;
}

function isProblem(kind, key, evidence) {
  if (kind === 'fieldIntegrity' && key === 'fields') return () => true;
  if (kind === 'dateOrder' && key === 'rows') {
    const violations = new Set(evidence.violations);
    return (row) => violations.has(row.row);
  }
  return problemRow;
}

// Project only after all checks have run. In particular, a late failure always survives sampling.
export function projectRule(rule, { includeEvidence, evidenceMode = 'failures', debug }) {
  const { evidence, ...base } = rule;
  if (includeEvidence === false || !evidence) return base;
  const projected = { ...evidence };
  for (const key of rowGroups) {
    const rows = evidence[key];
    if (!Array.isArray(rows)) continue;
    const problem = isProblem(rule.kind, key, evidence);
    const bad = rows.filter(problem);
    let samples = 0;
    const keep = evidenceMode === 'summary' ? [] : evidenceMode === 'full' ? rows :
      rows.filter((row) => problem(row) || samples++ < 2);
    if (keep.length !== rows.length || evidenceMode === 'summary') {
      projected[key + 'Total'] = rows.length;
      projected[key + 'Problems'] = bad.length;
    }
    projected[key] = keep.map((row) => {
      const result = { ...row };
      if (!debug && rule.kind === 'typography') delete result.sources;
      if (evidenceMode === 'failures' && Array.isArray(row.cells) && row.cells.length > 2) {
        let count = 0;
        result.cells = row.cells.filter((cell) => problemRow(cell) || count++ < 2);
        result.cellsTotal = row.cells.length;
      }
      return result;
    });
  }
  if (evidenceMode === 'summary') {
    const summary = counts(projected);
    for (const [name, items] of Object.entries(evidence)) {
      if (Array.isArray(items)) summary[name + 'Total'] = items.length;
    }
    return { ...base, evidence: summary };
  }
  return { ...base, evidence: projected };
}

function counts(evidence) {
  return Object.fromEntries(Object.entries(evidence ?? {}).filter(([key, v]) =>
    typeof v === 'number' || typeof v === 'boolean' || ['reason', 'code', 'field'].includes(key)));
}

function summarize({ id, kind, op, status, evidence, message, error, examples, mismatches }) {
  const problems = rowGroups.flatMap((key) => {
    if (!Array.isArray(evidence?.[key])) return [];
    const rows = evidence[key].filter(isProblem(kind, key, evidence));
    if (kind !== 'tableStructure') return rows;
    return rows.flatMap((row) => {
      const cells = row.cells?.filter(problemRow);
      return cells?.length ? cells.map((cell) => ({ ...cell, tableOrdinal: row.tableOrdinal })) : [row];
    });
  });
  if (kind === 'dateOrder') problems.push(...(evidence?.invalid ?? []));
  if (kind === 'emptyCells' && status === 'failed') problems.push(...(evidence?.examples ?? []));
  if (kind === 'citationCoverage' && status !== 'passed') {
    for (const key of ['missingReferences', 'duplicateReferences', 'uncitedReferences', 'unparsed']) {
      if (key === 'uncitedReferences' && evidence?.requireAllReferenced === false) continue;
      for (const value of evidence?.[key] ?? []) problems.push({ reason: key, value });
    }
    problems.push(...(evidence?.sources?.mismatches ?? []));
  }
  const failedItems = problems.slice(0, 3);
  return {
    id, kind: kind ?? op, status, ...counts(evidence), mismatches,
    ...(problems.length && { problemCount: problems.length }),
    ...(status !== 'passed' && {
      message: message ?? error?.message,
      failedItems: failedItems.length ? failedItems : examples?.slice(0, 3),
    }),
  };
}

export function encode(value, budget = 8000) {
  const json = JSON.stringify(value);
  if (json.length <= budget) return json;
  const data = value.result ?? value.checks ?? value.details?.checks ?? value.details ?? value;
  const results = data?.results ?? (Array.isArray(data?.required) && data.advisory ? [...data.required, ...data.advisory] : []);
  const rules = Array.isArray(results) ? results.flatMap((r) => Array.isArray(r?.rules) ? r.rules : [r])
    .filter((r) => r?.status).map(summarize) : [];
  const summary = {
    version: value.version, profilePath: value.profilePath, templatePath: value.templatePath, rulesPath: value.rulesPath,
    status: value.status, skippedNoop: value.skippedNoop, code: value.code, message: value.message, output: value.output,
    ok: data?.ok, passed: data?.passed, failed: data?.failed, unknown: data?.unknown,
    automatedOk: data?.automatedOk, unresolved: data?.unresolved, stageMissing: data?.stageMissing,
    missingRules: data?.missingRules, manualChecks: data?.manualChecks,
    truncated: true, characters: json.length,
    ...(rules.length && { rules }),
  };
  try {
    const file = join(mkdtempSync(join(tmpdir(), 'verse-report-')), 'report.json');
    writeFileSync(file, json, { mode: 0o600, flag: 'wx' });
    summary.fullReportPath = file;
  } catch (error) {
    // Preserve the original outcome, including successful publication, if storage is unavailable.
    summary.reportError = error.code ?? 'REPORT_WRITE_FAILED';
  }
  if (Array.isArray(data?.operations?.read) && Array.isArray(data?.operations?.write) &&
      [...data.operations.read, ...data.operations.write].every((name) => typeof name === 'string')) {
    summary.total = data.total;
    summary.operations = data.operations;
  }
  if (data?.op && data?.parameters) {
    summary.op = data.op;
    summary.mode = data.mode;
    summary.description = data.description;
    summary.required = data.required ?? data.parameters.required;
    const fields = data.parameters.properties ?? data.parameters;
    summary.parameters = Object.fromEntries(Object.entries(fields).map(([name, schema]) =>
      [name, schema.type ?? schema.$ref ?? schema.enum ?? (schema.oneOf ? 'oneOf' : 'unknown')]));
    if (fields.inline?.properties) summary.inline = fields.inline.properties;
    summary.hint = 'Project a schema with path, e.g. parameters.properties.inline, or request --full.';
  }
  if (Array.isArray(data?.items) && data.items.every((item) => item?.op && item?.parameters))
    summary.items = data.items.map(({ op, mode, parameters }) => ({ op, mode, fields: Object.keys(parameters.properties ?? parameters) }));
  if (JSON.stringify(summary).length <= budget) return JSON.stringify(summary);
  delete summary.inline;
  delete summary.items;
  if (summary.operations) {
    // Share common prefixes so that a complete catalog fits even when the SDK exposes hundreds of names.
    summary.operations = Object.fromEntries(Object.entries(summary.operations).map(([mode, names]) => {
      const groups = Object.create(null);
      for (const name of names) {
        const prefix = name.slice(0, name.lastIndexOf('.') + 1);
        (groups[prefix] ??= []).push(name.slice(prefix.length));
      }
      return [mode, Object.fromEntries(Object.entries(groups).map(([key, list]) => [key, list.join(' ')]))];
    }));
    summary.operationFormat = 'mode -> prefix -> space-separated suffixes';
  }
  if (rules.length) {
    summary.rules = rules.map(({ failedItems, ...rule }) => ({ ...rule, ...(failedItems && {
      failedItems: failedItems.map(({ id, nodeId, imageId, status, index, sectionIndex, row, column, tableOrdinal, missing, different, reason, value, suggestedFix }) =>
        ({ id, nodeId, imageId, status, index, sectionIndex, row, column, tableOrdinal, missing, different, reason, value, suggestedFix })),
    }) }));
    if (JSON.stringify(summary).length > budget)
      summary.rules = summary.rules.map(({ id, kind, status, problemCount, count, failedItems }) => ({
        id, kind, status, problemCount, count,
        ...(failedItems && { failedItems: failedItems.map(({ suggestedFix, ...row }) => row) }),
      }));
    if (JSON.stringify(summary).length > budget)
      summary.rules = rules.map(({ id, kind, status, problemCount, count }) => ({ id, kind, status, problemCount, count }));
    if (JSON.stringify(summary).length > budget) {
      summary.rules = summary.rules.filter((r) => r.status !== 'passed');
      summary.omittedRules = rules.length - summary.rules.length;
      while (summary.rules.length && JSON.stringify(summary).length > budget) {
        summary.rules.pop();
        summary.omittedRules++;
      }
    }
  }
  if (JSON.stringify(summary).length > budget) {
    for (const key of ['manualChecks', 'missingRules', 'message', 'description', 'parameters', 'operations']) {
      if (Array.isArray(summary[key])) summary[key + 'Count'] = summary[key].length;
      delete summary[key];
    }
  }
  if (JSON.stringify(summary).length > budget) {
    const { version, status, code, ok, passed, failed, unknown, truncated, characters, fullReportPath, reportError } = summary;
    const minimal = { version, status, code, ok, passed, failed, unknown, truncated, characters, fullReportPath, reportError };
    return JSON.stringify(minimal);
  }
  return JSON.stringify(summary);
}
