import { acceptanceResult } from './acceptance-evidence.mjs';
import { storyText, uninspectedParts } from './package-evidence.mjs';

const defaultPattern = /\{\{[^{}]+\}\}|\b(?:TODO|TBD|FIXME)\b|【待(?:填|补)[^】]*】|^(?:待填(?:写)?|待补充|待完善)$/iu;
const normalized = (s) => s.normalize('NFKC').toLowerCase().replace(/\s+/gu, ' ').trim();

export function checkBlindReview(rule, pkg) {
  if (!pkg) return acceptanceResult(rule, 'unknown', 'Inspect a versioned DOCX export.');
  const { blocks, coverage } = storyText(pkg);
  const gaps = [...new Set([...coverage.missing, ...uninspectedParts(pkg)])];
  const identities = rule.args.identities.map(normalized);
  const patterns = [defaultPattern, ...(rule.args.placeholderPatterns ?? []).map((p) => new RegExp(p, 'iu'))];
  let matches = 0;
  const examples = [];
  for (const { text, nodeId, region } of blocks) {
    const value = normalized(text);
    for (const [type, rules, match] of [
      ['identity', identities, (p) => value.includes(p)],
      ['placeholder', patterns, (p) => p.test(text.trim()) || p.test(value)],
    ]) rules.forEach((p, index) => {
      if (match(p)) {
        matches++;
        if (examples.length < 20) examples.push({ type, index, nodeId, region });
      }
    });
  }
  const status = matches ? 'failed' : gaps.length ? 'unknown' : 'passed';
  return acceptanceResult(rule, status, 'Checked known identity and draft markers in stored DOCX XML.', {
    matches, examples, coverage: { ...coverage, missing: gaps },
  });
}
