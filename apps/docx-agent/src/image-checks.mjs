import { acceptanceResult } from './acceptance-evidence.mjs';

export function checkImages(rule, rows, exact) {
  const { args } = rule;
  const accessibility = rule.kind === 'mediaAccessibility';
  const images = rows.map((row) => {
    const image = accessibility ? row.exact : row;
    const checks = {};
    if (accessibility && args.requireAlt !== false) checks.alt = row.hasAlt;
    if (!accessibility && args.requireAnchored !== false)
      checks.anchor = image?.paragraphIndex > 0 ? true : undefined;
    if (args.kinds) {
      const kind = exact ? image?.kind : row.placement;
      checks.kind = kind && args.kinds.includes(kind);
    }
    if (args.requireCaption !== false) checks.caption = exact ? (image?.captionNodeId ? true : undefined) : row.hasCaption;
    if (args.requireSamePage ?? exact) checks.samePage = image?.samePage;
    if (args.requireCaptionBelow ?? exact) checks.below = image?.samePage === false ? false : image?.captionBelow;
    const values = Object.values(checks);
    const missing = Object.keys(checks).filter((key) => checks[key] == null);
    return { imageId: row.imageId, alt: row.alt, hasAlt: row.hasAlt, captionText: row.captionText, exact: image,
      checks, missing, status: values.includes(false) ? 'failed' : missing.length ? 'unknown' : 'passed' };
  });
  const countOk = images.length >= (args.minImages ?? 0);
  const failed = !countOk || images.some((i) => i.status === 'failed');
  const unknown = !images.length || images.some((i) => i.status === 'unknown');
  return acceptanceResult(rule, failed ? 'failed' : unknown ? 'unknown' : 'passed', 'Checked images and their paired figure captions.', {
    imageCount: images.length, countOk, images,
  });
}
