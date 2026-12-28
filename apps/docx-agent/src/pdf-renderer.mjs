import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import { promisify } from 'node:util';
import { readFile, writeFile, mkdtemp, rm } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { fail } from './contracts.mjs';
import { paragraphText, structure } from './docx-structure.mjs';
import { staticEntries } from './static-toc.mjs';
import { children, descendants, attr } from './package-evidence.mjs';
import { acceptanceResult } from './acceptance-evidence.mjs';

const execute = promisify(execFile);
const script = fileURLToPath(new URL('../scripts/pdf-evidence.py', import.meta.url));
const digest = (data) => createHash('sha256').update(data).digest('hex');
const normalize = (s) => String(s ?? '').replace(/\s+/gu, '');
const installed = 'C:/Program Files/LibreOffice/program/soffice.com';
const numericFooter = (text) => /^(?:[-–—]\s*)?(\d+)(?:\s*[-–—])?$/u.exec(text)?.[1];

export async function pdfEvidence(path, timeout) {
  try {
    const { stdout } = await execute(process.env.VERSE_PYTHON ?? (process.platform === 'win32' ? 'python' : 'python3'),
      ['-X', 'utf8', '-B', script, path], { windowsHide: true, timeout, maxBuffer: 64 * 1024 * 1024 });
    return JSON.parse(stdout);
  } catch (error) {
    if (error.code === 'ENOENT' || error.stderr?.includes('ModuleNotFoundError'))
      fail('RENDERER_UNAVAILABLE', 'Install Python and PyMuPDF or set VERSE_PYTHON.');
    fail('RENDER_FAILED', 'PDF text extraction failed: ' + error.message.slice(0, 300));
  }
}

function footerNumbers(page, lines, height) {
  return lines.filter((l) => l.page === page.page && l.topPt >= page.heightPt - height)
    .flatMap((l) => numericFooter(l.text) ? [{ number: Number(numericFooter(l.text)), leftPt: l.leftPt, topPt: l.topPt }] : []);
}

export function checkFooterPages(rule, manifest) {
  const { firstPage = 1, lastPage = manifest.pdf.pages, start = 1, blankBefore = false, bottomPt = 60 } = rule.args;
  if (!manifest.pdfLines) return acceptanceResult(rule, 'unknown', 'PDF coordinates missing.');
  const checks = [];
  for (const page of manifest.pages) {
    if (page.page > lastPage || (page.page < firstPage && !blankBefore)) continue;
    const numbers = footerNumbers(page, manifest.pdfLines, bottomPt);
    const expected = page.page < firstPage ? null : page.page - firstPage + start;
    checks.push({ page: page.page, numbers, expected, ok: expected === null ? !numbers.length :
      numbers.length === 1 && numbers[0].number === expected });
  }
  const complete = firstPage <= lastPage && lastPage <= manifest.pdf.pages &&
    checks.length === lastPage - (blankBefore ? 1 : firstPage) + 1;
  const status = !complete || checks.some((c) => !c.ok) ? 'failed' : !manifest.pdfLines.length ? 'unknown' : 'passed';
  return acceptanceResult(rule, status, 'Checked printed decimal page numbers in the PDF footer band.',
    { checks, engine: manifest.engine, pdfSha256: manifest.pdf.sha256, sourceSha256: manifest.sourceSha256 });
}

export function attachStaticToc(manifest, body) {
  if (manifest.toc?.length) return;
  const entries = staticEntries(body);
  if (entries.length) manifest.toc = [{ static: true, index: 1, entries }];
}

function pdfManifest(bytes, pdf, evidence, blocks, engine) {
  const { body, level } = structure(bytes);
  const { pages, lines, outline } = evidence;
  const paragraphs = [], bookmarks = [], mapped = [];
  const candidates = new Map();
  for (const l of lines) {
    const key = normalize(l.text);
    if (!candidates.has(key)) candidates.set(key, []);
    candidates.get(key).push(l);
  }
  // Ambiguous repeated strings cannot establish a paragraph's page by occurrence alone.
  const unique = (text) => {
    const hits = candidates.get(normalize(text));
    if (hits?.length === 1) return hits[0];
  };
  for (const [i, p] of children(body, 'p').entries()) {
    const text = paragraphText(p);
    const outlineLevel = level(p);
    const titles = outline.filter(([, t, page]) => normalize(t) === normalize(text) && page > 0);
    const line = unique(text);
    const page = outlineLevel && titles.length === 1 ? titles[0][2] : line?.page;
    if (!page || !pages[page - 1]) continue;
    const paragraphIndex = i + 1;
    paragraphs.push({ text, paragraphIndex, page, outlineLevel, leftPt: line?.leftPt, topPt: line?.topPt });
    const printed = footerNumbers(pages[page - 1], lines, 60);
    for (const bookmark of descendants(p, 'bookmarkStart')) {
      const name = attr(bookmark, 'name');
      if (name) bookmarks.push({ name, paragraphIndex, story: '1', page,
        adjustedPage: printed.length === 1 ? printed[0].number : printed.length ? undefined : page });
    }
  }
  const subjects = blocks.filter((b) => normalize(b.text));
  for (const block of subjects) {
    const line = unique(block.text);
    if (line) mapped.push({ ...line, nodeId: block.nodeId, type: block.type, evidence: 'pdf-unique-line' });
  }
  const manifest = { engine, exact: true, pdf: { pages: pages.length, sha256: digest(pdf) }, pages, paragraphs, bookmarks,
    blocks: { total: mapped.length, unmappedWordParagraphs: subjects.length - mapped.length, items: mapped },
    pdfLines: lines, toc: [], diagnostics: { mapping: 'unique normalized PDF line or PDF outline heading' } };
  attachStaticToc(manifest, body);
  return manifest;
}

export async function renderPdf(file, blocks, { engine, pdf, timeoutMs = 180000 }) {
  const dir = await mkdtemp(join(tmpdir(), 'verse-pdf-'));
  const path = join(dir, 'candidate.pdf');
  try {
    const bytes = await readFile(file);
    if (engine === 'pdf') {
      const data = Buffer.from(pdf.data, 'base64');
      if (digest(bytes) !== pdf.sourceSha256 || digest(data) !== pdf.sha256)
        fail('STALE_PDF', 'The supplied DOCX or PDF digest does not match the evidence pair.');
      await writeFile(path, data);
    } else {
      const source = join(dir, 'candidate.docx');
      await writeFile(source, bytes);
      const program = process.env.VERSE_SOFFICE ?? (existsSync(installed) ? installed : 'soffice');
      try {
        await execute(program, ['-env:UserInstallation=' + pathToFileURL(join(dir, 'profile')).href,
          '--headless', '--norestore', '--convert-to', 'pdf', '--outdir', dir, source], { timeout: timeoutMs, windowsHide: true });
      } catch (error) {
        if (error.code === 'ENOENT') fail('RENDERER_UNAVAILABLE', 'Install LibreOffice or set VERSE_SOFFICE.');
        fail('RENDER_FAILED', error.message);
      }
      if (!existsSync(path)) fail('RENDER_FAILED', 'LibreOffice did not produce a PDF.');
    }
    return pdfManifest(bytes, await readFile(path), await pdfEvidence(path, timeoutMs), blocks, engine);
  } finally {
    await rm(dir, { recursive: true, force: true, maxRetries: 3 });
  }
}
