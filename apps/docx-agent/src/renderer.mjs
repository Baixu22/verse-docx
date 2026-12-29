import { normalizeText, isDrawingPlaceholder, attachAnchors } from './anchors-layout.mjs';
export { attachAnchors, parseCaptionText } from './anchors-layout.mjs';
import { renderPdf, pdfEvidence, attachStaticToc } from './pdf-renderer.mjs';
import { structure } from './docx-structure.mjs';
import { createHash } from 'node:crypto';
import { execFile } from 'node:child_process';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { fail } from './contracts.mjs';

const execFileAsync = promisify(execFile);
const script = fileURLToPath(new URL('../scripts/render-docx-pagination.ps1', import.meta.url));

function powershellPath() {
  if (process.platform !== 'win32') return 'pwsh';
  return process.env.SystemRoot
    ? join(process.env.SystemRoot, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe')
    : 'powershell.exe';
}

function mapParagraphs(blocks, paragraphs) {
  const byText = new Map();
  for (const block of blocks) {
    const text = normalizeText(block.text);
    if (!text) continue;
    const queue = byText.get(text) ?? [];
    queue.push(block);
    byText.set(text, queue);
  }
  const mapped = [];
  const unmatched = [];
  for (const paragraph of paragraphs) {
    const text = normalizeText(paragraph.text);
    if (!text || isDrawingPlaceholder(text)) continue;
    const queue = byText.get(text);
    const block = queue?.shift();
    if (block) {
      mapped.push({
        nodeId: block.nodeId,
        type: block.type,
        text: block.text,
        paragraphIndex: paragraph.paragraphIndex,
        page: paragraph.page,
        section: paragraph.section,
        leftPt: paragraph.leftPt,
        topPt: paragraph.topPt,
        style: paragraph.style,
        inTable: paragraph.inTable,
        evidence: 'word-com-paragraph-match',
      });
    } else {
      if (!isDrawingPlaceholder(text)) unmatched.push(paragraph);
    }
  }
  return { mapped, unmatched };
}

export async function renderDocument(file, blocks = [], options = {}) {
  if (options.engine === 'libreoffice' || options.engine === 'pdf') return renderPdf(file, blocks, options);
  if (process.platform !== 'win32') fail('RENDERER_UNAVAILABLE', 'The word engine requires Microsoft Word COM on Windows. Choose libreoffice or pdf.');
  const directory = await mkdtemp(join(tmpdir(), '.verse-docx-render-'));
  const outputJson = join(directory, 'manifest.json');
  const pdfPath = join(directory, 'render.pdf');
  try {
    await execFileAsync(powershellPath(), [
      '-NoProfile',
      '-ExecutionPolicy',
      'Bypass',
      '-File',
      script,
      '-InputPath',
      file,
      '-OutputJson',
      outputJson,
      '-PdfPath',
      pdfPath,
    ], { windowsHide: true, timeout: options.timeoutMs ?? 180000, maxBuffer: 8 * 1024 * 1024 });
    const manifest = JSON.parse((await readFile(outputJson, 'utf8')).replace(/^\uFEFF/u, ''));
    manifest.pdf = {
      ...(manifest.pdf ?? {}),
      sha256: createHash('sha256').update(await readFile(pdfPath)).digest('hex'),
    };
    if (options.footerEvidence) {
      const { pages, lines } = await pdfEvidence(pdfPath, options.timeoutMs);
      manifest.pdfLines = lines;
      manifest.pages = pages.map((page, i) => ({ ...manifest.pages?.[i], ...page }));
    }
    if (!manifest.toc?.length) attachStaticToc(manifest, structure(await readFile(file)).body);
    const mapping = mapParagraphs(blocks, manifest.paragraphs ?? []);
    manifest.blocks = {
      total: mapping.mapped.length,
      unmappedWordParagraphs: mapping.unmatched.length,
      items: mapping.mapped,
    };
    manifest.captions = attachAnchors(manifest, mapping.mapped);
    manifest.diagnostics = {
      unmappedWordParagraphs: mapping.unmatched.slice(0, 20).map((item) => ({
        paragraphIndex: item.paragraphIndex,
        page: item.page,
        text: item.text,
      })),
      mapping: 'normalized exact paragraph text with occurrence order',
    };
    if (!options.includeRawParagraphs) delete manifest.paragraphs;
    if (!options.includeRawFields && !options.includeRawRelations) delete manifest.fields;
    if (!options.includeRawRelations) delete manifest.bookmarks;
    return manifest;
  } catch (error) {
    if (error.code === 'RENDERER_UNAVAILABLE') throw error;
    if (error.code === 'ENOENT') fail('RENDERER_UNAVAILABLE', 'PowerShell or the Word pagination script is unavailable.');
    const detail = error.stderr || error.stdout || error.message;
    if (/stage 'open-word'/i.test(String(detail)))
      fail('RENDERER_UNAVAILABLE', 'Microsoft Word COM could not be started.');
    fail('RENDER_FAILED', String(detail).slice(0, 2000));
  } finally {
    await rm(directory, { recursive: true, force: true, maxRetries: 3 });
  }
}
