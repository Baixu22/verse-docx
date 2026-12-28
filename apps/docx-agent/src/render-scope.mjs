import { createHash } from 'node:crypto';
import { createReadStream } from 'node:fs';
import { fail } from './contracts.mjs';
import { renderDocument } from './renderer.mjs';

const exactViews = new Set(['verse.media', 'verse.captions', 'verse.toc', 'verse.crossReferences']);
const fileRules = new Set(['footerPageNumbers', 'tableBorders', 'tableShading', 'typography', 'runningStories', 'equations', 'pagination', 'toc', 'crossReferences', 'imageAnchors', 'blindReview', 'paginationLayout']);

export function requiresRenderedFile(query, fileMode) {
  const { op, args, expectFrom } = query;
  if (expectFrom && requiresRenderedFile(expectFrom, fileMode)) return true;
  if (op === 'sections.splitDocument' || op === 'verse.extractStyleProfile' || op === 'verse.render' || (exactViews.has(op) && args?.exact === true)) return true;
  if (op === 'verse.submissionCheck') return Array.isArray(args?.sources) && args.sources.some((source) =>
    Array.isArray(source?.stages) && source.stages.some((s) => typeof s === 'string' && s.trim() === String(args.stage).trim()) &&
    requiresRenderedFile({ op: 'verse.acceptance', args: { rules: source.rules } }, fileMode));
  return op === 'verse.acceptance' && args?.rules?.some(({ kind, args: rule = {} }) => (
    fileRules.has(kind) || (kind === 'citationCoverage' && rule.requireSuperscript) || (kind === 'requiredText' && rule.scope === 'document') ||
    (kind === 'tableStructure' && Array.isArray(rule.items) && rule.items.some((item) => item?.repeatHeaderRows !== undefined)) ||
    (kind === 'captions' && (rule.exact === true || (fileMode && rule.exact !== false))) ||
    (kind === 'mediaAccessibility' && (rule.exact !== false || rule.requireSamePage === true || rule.requireCaptionBelow === true))
  ));
}

export async function fingerprint(file) {
  if (!file) return 'new';
  const hash = createHash('sha256');
  for await (const part of createReadStream(file)) hash.update(part);
  return hash.digest('hex');
}

export async function renderScope(context, run) {
  const renders = new Map();
  const stableFile = context.sourceVersion ? context.sourceFile : undefined;
  const scope = {
    ...context,
    async render(blocks, options = {}) {
      const timeoutMs = options.timeoutMs ?? 180000;
      const { engine = context.engine ?? 'word', pdf, footerEvidence } = options;
      const key = JSON.stringify([timeoutMs, engine, footerEvidence, pdf?.sourceSha256, pdf?.sha256,
        pdf && createHash('sha256').update(pdf.data).digest('hex')]);
      if (!renders.has(key)) renders.set(key, (async () => {
        if (!stableFile) fail('RENDER_SOURCE_MISSING', 'Export an isolated DOCX snapshot through the document owner, then audit that file.');
        const candidate = stableFile;
        const sourceSha256 = await fingerprint(candidate);
        if (context.sourceVersion && context.sourceVersion !== sourceSha256)
          fail('STALE_SOURCE', 'The file changed before rendering.');
        const manifest = await renderDocument(candidate, blocks, { timeoutMs, engine, pdf, footerEvidence, includeRawParagraphs: true, includeRawRelations: true });
        if ((await fingerprint(candidate)) !== sourceSha256) fail('STALE_SOURCE', 'The file changed during rendering.');
        if (manifest.exact !== true || !Number.isSafeInteger(manifest.pdf?.pages) || manifest.pdf.pages < 1)
          fail('INCOMPLETE_RENDER', 'The renderer did not return exact PDF pagination.');
        return { ...manifest, sourceSha256 };
      })());
      const { paragraphs, fields, bookmarks, pdfLines, ...manifest } = await renders.get(key);
      return {
        ...manifest,
        ...(footerEvidence && { pdfLines }),
        ...(options.includeRawParagraphs && { paragraphs }),
        ...((options.includeRawFields || options.includeRawRelations) && { fields }),
        ...(options.includeRawRelations && { bookmarks }),
      };
    },
  };
  return run(scope);
}
