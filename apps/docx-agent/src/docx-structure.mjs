import { strToU8, unzipSync, zipSync } from 'fflate';
import xml from 'xml-js';
import { fail } from './contracts.mjs';
import { child, descendants, attr, textOf } from './package-evidence.mjs';

const main = 'word/document.xml';
export function unpack(bytes) {
  let size = 0;
  const names = new Set();
  const files = unzipSync(bytes, { filter({ name, originalSize }) {
    size += originalSize;
    if (size > 128 * 1024 * 1024 || (name === main && originalSize > 64 * 1024 * 1024))
      fail('INCOMPLETE_PACKAGE', 'DOCX exceeds the rewrite budget.');
    if (names.has(name) || name === '__proto__' || /^_xmlsignatures\//iu.test(name))
      fail('TOC_CACHE_UNSUPPORTED', 'Cannot safely rewrite a signed or ambiguous package.');
    names.add(name);
    return true;
  } });
  if (!files[main]) fail('INCOMPLETE_PACKAGE', 'The main document part is missing.');
  return files;
}

export const element = (name, attrs = {}, elements = []) => ({
  type: 'element', name: 'w:' + name, elements,
  attributes: Object.fromEntries(Object.entries(attrs).map(([k, v]) => ['w:' + k, String(v)])),
});
export const paragraphText = (node) => descendants(node, 't').map(textOf).join('').trim();
export function serializeXml(tree) {
  return xml.js2xml(tree, { attributeValueFn: (_, key, name, el) => String(el.attributes[key])
    .replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;') });
}

export function structure(bytes) {
  const files = unpack(bytes);
  function parse(name) {
    const source = new TextDecoder('utf-8', { fatal: true }).decode(files[name]);
    if (/<!DOCTYPE/iu.test(source)) fail('INCOMPLETE_PACKAGE', 'Unsupported XML declaration.');
    return xml.xml2js(source, { captureSpacesBetweenElements: true });
  }
  const tree = parse(main);
  const body = child(child(tree, 'document'), 'body');
  if (!body) fail('INCOMPLETE_PACKAGE', 'Missing document body.');
  const styles = files['word/styles.xml'] ? descendants(parse('word/styles.xml'), 'style') : [];
  function level(p) {
    if (p.name !== 'w:p') return;
    let props = child(p, 'pPr');
    let id = attr(child(props, 'pStyle'), 'val');
    const seen = new Set();
    for (;;) {
      const outline = attr(child(props, 'outlineLvl'), 'val');
      if (outline != null) return Number(outline) + 1;
      if (!id || seen.has(id)) break;
      seen.add(id);
      const s = styles.find((s) => attr(s, 'styleId') === id);
      const match = /^(?:heading|标题)\s*([1-9])$/iu.exec(attr(child(s, 'name'), 'val') ?? id);
      if (match) return Number(match[1]);
      props = child(s, 'pPr');
      id = attr(child(s, 'basedOn'), 'val');
    }
  }
  function pack() {
    files[main] = strToU8(serializeXml(tree));
    return zipSync(files, { level: 3 });
  }
  return { body, level, pack, files, root: child(tree, 'document') };
}
