import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rename, rm, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { strToU8, unzipSync, zipSync } from 'fflate';
import xml from 'xml-js';
import { fail } from './contracts.mjs';
import { children, textOf } from './package-evidence.mjs';
import { fingerprint, renderScope } from './render-scope.mjs';
import { checkToc } from './target-checks.mjs';

const main = 'word/document.xml';
const maxPasses = 3;
const unsupported = (message, row) => fail('TOC_CACHE_UNSUPPORTED', message, row);

function unpack(bytes) {
  let size = 0;
  const names = new Set();
  const files = unzipSync(bytes, { filter({ name, originalSize }) {
    size += originalSize;
    if (size > 128 * 1024 * 1024 || (name === main && originalSize > 64 * 1024 * 1024))
      fail('INCOMPLETE_PACKAGE', 'DOCX exceeds the TOC refresh budget.');
    if (names.has(name) || name === '__proto__' || /^_xmlsignatures\//iu.test(name))
      unsupported('Cannot safely rewrite this signed or ambiguous package.');
    names.add(name);
    return true;
  } });
  if (!files[main]) unsupported('The main document part is missing.');
  return files;
}

function pageLabel(previous, page) {
  // 使用分节重排后的页码，保留原有数字形式。
  if (/^\d+$/u.test(previous)) return String(page).padStart(previous.startsWith('0') ? previous.length : 1, '0');
  if (page > 3999 || !/^(?:[IVXLCDM]+|[ivxlcdm]+)$/u.test(previous)) unsupported('Unsupported page number format.');
  let label = '';
  for (const [n, token] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'],
    [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']]) {
    label += token.repeat(Math.floor(page / n));
    page %= n;
  }
  return previous === previous.toLowerCase() ? label.toLowerCase() : label;
}

// 复合域可以跨段。仅处理目录结果中的 PAGEREF，不碰正文指向同一书签的交叉引用。
function indexCaches(tree) {
  const tables = [], stack = [], labels = [];
  function visit(node) {
    const field = stack.at(-1);
    const table = stack[0]?.table;
    if (node.name === 'w:fldChar') {
      const type = node.attributes?.['w:fldCharType'];
      if (type === 'begin') {
        const lock = node.attributes?.['w:fldLock'] ?? '0';
        stack.push({ code: '', locked: !/^(?:0|false|off)$/iu.test(lock) });
      } else if (type === 'separate' && field && !field.result) {
        field.result = true;
        const code = field.code.trim();
        if (/^TOC(?:\s|$)/iu.test(code) && stack.length === 1) {
          field.table = [];
          tables.push(field.table);
        } else if (table) {
          const match = /^PAGEREF\s+(?:"([^"]+)"|([^\s"\\]+))(?:\s+\\h)?(?:\s+\\\*\s+MERGEFORMAT)?$/iu.exec(code);
          if (!match || stack.length !== 2) unsupported('Expected an absolute PAGEREF within the TOC.');
          field.target = match[1] ?? match[2];
          field.locked ||= stack[0].locked;
          table.push(field);
        }
      } else if (type === 'end' && field) stack.pop();
      else unsupported('Unbalanced document field.');
    } else if (node.name === 'w:instrText' && field && !field.result) {
      field.code += textOf(node);
    } else if (node.name === 'w:t') {
      const text = node.elements?.[0];
      if (node.elements?.length === 1 && text.type === 'text' && /^(?:\d+|[ivxlcdm]+)$/iu.test(text.text.trim()))
        labels.push(text);
      if (field?.target) {
        if (field.cache || !text || labels.at(-1) !== text) unsupported('Expected one numeric text run per page result.');
        field.cache = text;
      }
    } else if (table && ['w:fldSimple', 'w:del', 'w:ins', 'w:txbxContent', 'mc:AlternateContent'].includes(node.name)) {
      unsupported('The TOC contains alternate, tracked or unsupported fields.');
    }
    for (const child of children(node)) visit(child);
  }
  visit(tree);
  if (stack.length) unsupported('Unterminated document field.');
  return { tables, labels };
}

function revise(files, manifest, entries) {
  const source = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(files[main]);
  if (/<!DOCTYPE/iu.test(source)) unsupported('Unsupported XML declaration.');
  const tree = xml.xml2js(source);
  const { tables, labels } = indexCaches(tree);
  if (tables.length !== manifest.toc.length || tables.some((rows, i) => rows.length !== manifest.toc[i].entries.length))
    unsupported('Word rows do not correspond one-to-one to stored TOC page fields.');
  const updates = [], replacements = new Map();
  for (const [index, field] of tables.flat().entries()) {
    const { target, tableIndex, index: entry, pageNumber: from, targetPageNumber, pageMatch } = entries[index];
    const row = { tableIndex, entry, target, from };
    if (field.target.toLowerCase() !== target.toLowerCase() || field.cache?.text.trim() !== from)
      unsupported('Stored TOC target or cached page differs from Word.', row);
    if (pageMatch) continue;
    if (field.locked) unsupported('Cannot change a locked TOC or page field.', row);
    const to = pageLabel(from, targetPageNumber);
    updates.push({ ...row, to });
    replacements.set(field.cache, to);
  }
  if (!updates.length) return updates;

  // 不重新序列化无关 XML。打包前按预期文本差异核对完整节点树，含目录外节点。
  let offset = 0;
  const patched = source.replace(/(<w:t(?:\s[^<>]*)?>\s*)(\d+|[ivxlcdm]+)(?=\s*<\/w:t>)/giu, (match, prefix, old) => {
    const text = labels[offset++];
    if (text?.text.trim() !== old) unsupported('Ambiguous page text offsets.');
    const replacement = replacements.get(text);
    if (!replacement) return match;
    text.text = text.text.replace(old, replacement);
    return prefix + replacement;
  });
  if (offset !== labels.length || !isDeepStrictEqual(xml.xml2js(patched), tree))
    unsupported('Could not isolate the intended page text edits.');
  files[main] = strToU8(patched);
  return updates;
}

function render(sourceFile, sourceVersion) {
  return renderScope({ sourceFile, sourceVersion }, (scope) =>
    scope.render([], { includeRawParagraphs: true, includeRawRelations: true }));
}

// 只处理保存后的隔离候选件。再次排版移动标题或无法取得精确证据时，保留原候选件。
export async function refreshToc(candidate, paginate = render) {
  const dir = await mkdtemp(join(dirname(candidate), '.verse-toc-'));
  const staged = join(dir, 'candidate.docx');
  let current = candidate, original;
  const changes = [];
  try {
    for (let passes = 1; passes <= maxPasses; passes++) {
      const bytes = await readFile(current);
      const sourceSha256 = createHash('sha256').update(bytes).digest('hex');
      original ??= sourceSha256;
      const manifest = await paginate(current, sourceSha256);
      const { engine, pdf, exact } = manifest;
      if (!exact || !Number.isSafeInteger(pdf?.pages) || pdf.pages < 1 || !pdf.sha256 || manifest.sourceSha256 !== sourceSha256)
        fail('INCOMPLETE_RENDER', 'Expected exact pagination of the same saved candidate.');
      const { evidence } = checkToc({ args: { verifyPageTargets: true } }, manifest);
      const { tocCount, entryCount, entries } = evidence;
      const unresolved = entries.find((row) => !row.titleMatch || row.pageMatch === undefined || row.targetPage > pdf.pages);
      if (!tocCount || manifest.toc.some((table) => !table.entries.length) || unresolved)
        fail('TOC_UNVERIFIED', 'Each TOC must have rows with a unique matching heading and a known page.', { tocCount, entryCount, unresolved });
      const files = unpack(bytes);
      const updates = revise(files, manifest, entries);
      if (!updates.length) {
        if ((await fingerprint(candidate)) !== original) fail('STALE_CANDIDATE', 'Candidate changed during TOC refresh.');
        if (current === staged) await rename(staged, candidate);
        return { exact, engine, sourceSha256, pdf, tocCount, entryCount, passes, updated: changes.length, examples: changes.slice(0, 10) };
      }
      if (passes === maxPasses) fail('TOC_NOT_CONVERGED', 'TOC pages did not stabilize.', { passes, remaining: updates.slice(0, 10) });
      changes.push(...updates);
      await writeFile(staged, zipSync(files, { level: 3 }));
      current = staged;
    }
  } finally {
    await rm(dir, { recursive: true, force: true, maxRetries: 3 });
  }
}
