import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { unzipSync } from 'fflate';
import xml from 'xml-js';
import { fail } from './contracts.mjs';

export const local = (name) => name?.split(':').at(-1);
export const children = (node, name) => (node?.elements ?? []).filter((n) => n.type === 'element' && (!name || local(n.name) === name));
export const child = (node, name) => children(node, name)[0];
export const attr = (node, key) => Object.entries(node?.attributes ?? {}).find(([name]) => local(name) === key)?.[1];
export function descendants(node, name) {
  return children(node).flatMap((n) => local(n.name) === name ? [n] : descendants(n, name));
}
export function textOf(node) {
  return (node?.elements ?? []).map((n) => n.text ?? n.cdata ?? textOf(n)).join('');
}

export async function readPackage(context) {
  if (!context.sourceVersion || !context.sourceFile) return;
  const bytes = await readFile(context.sourceFile);
  if (createHash('sha256').update(bytes).digest('hex') !== context.sourceVersion)
    fail('STALE_SOURCE', 'The DOCX changed before reading package evidence.');
  const missing = [];
  let size = 0;
  const files = unzipSync(bytes, { filter(entry) {
    if (!/\.(?:xml|rels)$/iu.test(entry.name)) return false;
    size += entry.originalSize;
    if (size > 64 * 1024 * 1024) fail('INCOMPLETE_PACKAGE', 'XML exceeds the package evidence budget.');
    return true;
  } });
  const parts = new Map();
  for (const [name, data] of Object.entries(files)) {
    try {
      const source = new TextDecoder('utf-8', { fatal: true }).decode(data);
      if (/<!DOCTYPE/iu.test(source)) throw new Error('Unsupported document type.');
      const root = children(xml.xml2js(source))[0];
      if (!root) throw new Error('Missing XML root.');
      parts.set(name, root);
    } catch { missing.push(name); }
  }
  if (!parts.has('word/document.xml')) missing.push('word/document.xml');
  return { parts, missing, sourceSha256: context.sourceVersion };
}

function regionOf(path) {
  if (path === 'word/document.xml') return 'body';
  if (path.startsWith('docProps/')) return 'properties';
  if (/^word\/header/iu.test(path)) return 'headers';
  if (/^word\/footer/iu.test(path)) return 'footers';
  if (/^word\/(?:footnotes|endnotes)/iu.test(path)) return 'notes';
  if (/^word\/(?:comments|people)/iu.test(path)) return 'comments';
  return 'otherXml';
}

export function storyText(pkg, requested) {
  const regions = requested ?? ['body', 'headers', 'footers', 'notes', 'comments', 'properties', 'otherXml'];
  const blocks = [], scanned = [], missing = [...pkg.missing];
  for (const [part, root] of pkg.parts) {
    const region = regionOf(part);
    if (!regions.includes(region)) continue;
    scanned.push(part);
    let ordinal = 0;
    function push(text, field) {
      if (text) blocks.push({ text, nodeId: part + '#' + (++ordinal) + ':' + field, region });
    }
    function visit(node, inParagraph = false) {
      const name = local(node.name);
      const paragraph = name === 'p';
      if (paragraph || (!inParagraph && !children(node).length)) push(textOf(node), name);
      if (['altChunk', 'subDoc'].includes(name)) missing.push(part + ':' + name);
      for (const [key, value] of Object.entries(node.attributes ?? {})) {
        if (['author', 'initials', 'name', 'descr', 'title', 'Target', 'userId', 'email', 'instr', 'alt'].includes(local(key))) push(value, key);
      }
      for (const n of children(node)) visit(n, inParagraph || paragraph);
    }
    visit(root);
  }
  return { blocks, coverage: { regions, scanned, missing, sourceSha256: pkg.sourceSha256, scope: 'DOCX XML text and identity attributes' } };
}
