import { z } from 'zod';
import { isDeepStrictEqual } from 'node:util';
import { acceptanceRules } from './acceptance-contracts.mjs';
import { acceptanceResult } from './acceptance-evidence.mjs';

const text = z.string().trim().min(1);
const unique = (values) => new Set(values).size === values.length;
export const profileSchema = z.strictObject({
  school: text, program: text, stage: text,
  stages: z.array(z.strictObject({
    stage: text, requiredRules: z.array(text).min(1).refine(unique),
    manualChecks: z.array(text).refine(unique).optional(),
  })).min(1).refine((rows) => unique(rows.map((r) => r.stage))).optional(),
  sources: z.array(z.strictObject({
    source: text, edition: text, clause: text, stages: z.array(text).min(1), rules: acceptanceRules,
  })).min(1),
});
export const submissionSchema = profileSchema.required({ stages: true });

// The same id names the same policy decision across the selected authorities.
export function compileProfile(input) {
  const { sources, stages, ...selection } = profileSchema.parse(input);
  const activeStage = stages?.find((row) => row.stage === selection.stage);
  const decisions = new Map();
  for (const { rules, stages, ...origin } of sources) {
    if (!stages.includes(selection.stage)) continue;
    for (const rule of rules) {
      if (!decisions.has(rule.id)) decisions.set(rule.id, []);
      decisions.get(rule.id).push({ origin, rule });
    }
  }
  const conflicts = [], rules = [], provenance = [];
  for (const [id, choices] of decisions) {
    const rule = choices[0].rule;
    provenance.push({ id, origins: choices.map((c) => c.origin) });
    if (choices.some((c) => !isDeepStrictEqual(c.rule, rule))) conflicts.push({ id, choices });
    else rules.push(rule);
  }
  if (rules.length) acceptanceRules.parse(rules);
  const missingRules = (activeStage?.requiredRules ?? []).filter((id) => !rules.some((r) => r.id === id && r.severity === 'error'));
  return { ...selection, provenance, conflicts, rules, missingRules,
    stageMissing: !!stages && !activeStage, manualChecks: activeStage?.manualChecks ?? [] };
}

export function profileResult({ rules, ...profile }, rows) {
  const required = rows.filter((r) => r.severity === 'error');
  const advisory = rows.filter((r) => r.severity !== 'error');
  const complete = rows.length === rules.length && rules.every((r, i) => rows[i]?.id === r.id && rows[i]?.kind === r.kind && rows[i]?.severity === r.severity);
  const unresolved = profile.conflicts.length ? 'CONFLICTING_REQUIREMENTS'
    : !complete || !required.length || profile.stageMissing || profile.missingRules.length ? 'INCOMPLETE_PROFILE' : undefined;
  const automatedOk = !unresolved && required.every((r) => r.status === 'passed');
  return { ...profile, automatedOk, ok: automatedOk && !profile.manualChecks.length, required, advisory,
    unresolved: unresolved ?? (profile.manualChecks.length ? 'MANUAL_REVIEW_REQUIRED' : undefined) };
}

export async function verifyProfile(run, input) {
  const compiled = compileProfile(input);
  const response = compiled.rules.length && await run('read', { op: 'verse.acceptance', args: { rules: compiled.rules, includeEvidence: true } });
  const result = profileResult(compiled, response?.version ? response.result?.results ?? [] : []);
  return { ...result, version: response?.version };
}

export function checkAbstract(rule, blocks) {
  const { heading, keywordsLabel, separator, unit = 'characters', min, max, minKeywords, maxKeywords } = rule.args;
  const rows = blocks.filter((b) => !b.tableContext && ['paragraph', 'heading'].includes(b.type));
  const starts = rows.flatMap((b, i) => b.text.trim() === heading ? [i] : []);
  const body = rows.slice(starts[0] + 1);
  const stop = body.findIndex((b) => b.type === 'heading' || b.text.trim().startsWith(keywordsLabel));
  const tail = body[stop]?.text.trim();
  if (starts.length !== 1 || !tail?.startsWith(keywordsLabel))
    return acceptanceResult(rule, 'unknown', 'Cannot uniquely delimit abstract and keywords.', { starts, stop });
  const passage = body.slice(0, stop).map((b) => b.text).join(' ');
  const length = unit === 'words' ? (passage.match(/[\p{L}\p{N}]+/gu) ?? []).length : [...passage.replace(/\s/gu, '')].length;
  const raw = tail.slice(keywordsLabel.length).replace(/^\s*[:：]?\s*/u, '');
  const keywords = raw.split(separator).map((s) => s.trim());
  const delimiters = keywords.every((s) => s && !/[,，;；、]/u.test(s));
  const passed = length > 0 && !(length < min || length > max) && delimiters && !(keywords.length < minKeywords || keywords.length > maxKeywords);
  return acceptanceResult(rule, passed ? 'passed' : 'failed', 'Checked abstract and keyword boundaries.', {
    from: rows[starts[0]].nodeId, to: body[stop].nodeId, length, unit, keywords, delimiters,
  });
}
