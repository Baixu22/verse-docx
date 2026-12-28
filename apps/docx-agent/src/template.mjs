import { createHash } from 'node:crypto';
import { posix } from 'node:path';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import xml from 'xml-js';
import { attr, child, children, descendants } from './package-evidence.mjs';

// Build a new package from the final section and its formatting dependencies.
// Never carry the original body, review parts, document properties, or unused media into the shell.
export function blankTemplate(bytes, sourceSha256) {
  if (createHash('sha256').update(bytes).digest('hex') !== sourceSha256)
    throw new Error('The reference changed after extracting the profile.');
  let size = 0;
  const files = unzipSync(bytes, { filter(entry) {
    size += entry.originalSize;
    if (size > 256 * 1024 * 1024) throw new Error('Template exceeds the extraction limit.');
    return !entry.name.endsWith('/');
  } });
  const output = Object.create(null);
  const parse = (path) => children(xml.xml2js(strFromU8(files[path])))[0];
  const save = (path, root) => { output[path] = strToU8(xml.js2xml({ elements: [root] })); };
  const doc = parse('word/document.xml');
  const body = child(doc, 'body');
  const section = child(body, 'sectPr');
  if (!section || doc.name !== 'w:document') throw new Error('A final Word section is required.');
  // Linked stories inherit the last reference for their variant. Materialize these
  // references before dropping the preceding sections from the new document.
  const stories = new Map();
  const previous = descendants(body, 'p').map((p) => child(child(p, 'pPr'), 'sectPr')).filter(Boolean);
  for (const current of [...previous, section]) {
    for (const kind of ['headerReference', 'footerReference']) {
      for (const ref of children(current, kind)) stories.set(kind + ':' + attr(ref, 'type'), ref);
    }
  }
  const refs = new Set([...stories.values()].map((ref) => attr(ref, 'id')));
  section.elements = [...stories.values(), ...children(section).filter((n) => !['w:headerReference', 'w:footerReference'].includes(n.name))];
  body.elements = [{ type: 'element', name: 'w:p' }, section];
  doc.elements = [body];
  save('word/document.xml', doc);
  const root = parse('_rels/.rels');
  root.elements = children(root, 'Relationship').filter((r) => attr(r, 'Type').endsWith('/officeDocument'));
  save('_rels/.rels', root);
  const keep = new Set(['styles', 'stylesWithEffects', 'settings', 'fontTable', 'theme', 'numbering', 'webSettings']);
  function copyLinks(part) {
    const rels = posix.join(posix.dirname(part), '_rels', posix.basename(part) + '.rels');
    if (!files[rels]) return;
    const rel = parse(rels);
    rel.elements = children(rel, 'Relationship').filter((r) => {
      const kind = attr(r, 'Type').split('/').at(-1);
      if (part === 'word/document.xml') {
        if (!keep.has(kind) && !(['header', 'footer'].includes(kind) && refs.has(attr(r, 'Id')))) return false;
      } else if (!['image', 'font', 'theme'].includes(kind)) return false;
      if (attr(r, 'TargetMode') === 'External') return false;
      const target = posix.resolve('/', posix.dirname(part), decodeURIComponent(attr(r, 'Target'))).slice(1);
      if (!target.startsWith('word/') || !files[target]) throw new Error('Missing template part ' + target);
      if (!output[target]) {
        output[target] = files[target];
        copyLinks(target);
      }
      return true;
    });
    if (rel.elements.length) save(rels, rel);
  }
  copyLinks('word/document.xml');
  const types = parse('[Content_Types].xml');
  types.elements = children(types).filter((n) => !attr(n, 'PartName') || output[attr(n, 'PartName').slice(1)]);
  save('[Content_Types].xml', types);
  for (const ref of refs) {
    if (!output['word/_rels/document.xml.rels'] || !descendants(xml.xml2js(strFromU8(output['word/_rels/document.xml.rels'])), 'Relationship')
      .some((r) => attr(r, 'Id') === ref)) throw new Error('Unresolved header or footer reference.');
  }
  return zipSync(output);
}
