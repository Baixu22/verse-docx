import { posix } from 'node:path';
import { strToU8 } from 'fflate';
import xml from 'xml-js';
import { serializeXml } from './docx-structure.mjs';
import { fail } from './contracts.mjs';
import { attr, child, children, descendants } from './package-evidence.mjs';

const main = 'word/document.xml';
const types = '[Content_Types].xml';
const rels = (name) => posix.join(posix.dirname(name), '_rels', posix.basename(name) + '.rels');
const relationNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';
const node = (name, attributes) => ({ type: 'element', name, attributes, elements: [] });
const encodePath = (path) => path.split('/').map(encodeURIComponent).join('/');
const serialize = (root) => strToU8(serializeXml({ elements: [root] }));
const missing = (why) => fail('INCOMPLETE_PACKAGE', why);
const unsupported = (why) => fail('UNSUPPORTED_FRAGMENT', why);

function parse(files, name) {
  if (!Object.hasOwn(files, name)) missing('Missing DOCX part ' + name);
  try {
    const source = new TextDecoder('utf-8', { fatal: true }).decode(files[name]);
    if (!/<!DOCTYPE/iu.test(source)) {
      const roots = children(xml.xml2js(source, { captureSpacesBetweenElements: true }));
      if (roots.length === 1) return roots[0];
    }
  } catch { /* Report the part name without leaking document contents. */ }
  missing('Invalid XML part ' + name);
}

function one(choices, label, optional = false) {
  if (choices.length > 1 || (!optional && !choices.length)) missing('Missing or ambiguous ' + label);
  return choices[0];
}

function resolvePart(owner, target) {
  let path;
  try { path = decodeURIComponent(target.split('#')[0]); } catch { missing('Invalid part URI.'); }
  if (!path || /[\\:?#\0]/u.test(path)) missing('Invalid package relationship.');
  path = posix.normalize(path.startsWith('/') ? path.slice(1) : posix.join(posix.dirname(owner), path));
  if (path === '..' || path.startsWith('../') || path.startsWith('/') || path === '__proto__')
    missing('Relationship outside the package.');
  return path;
}

function mergeNamespaces(from, to) {
  const attrs = to.attributes ??= {};
  for (const [key, val] of Object.entries(from.attributes ?? {})) {
    if (key.startsWith('xmlns:')) {
      if (attrs[key] && attrs[key] !== val) unsupported('Conflicting namespace prefix ' + key);
      attrs[key] = val;
    } else if (key === 'mc:Ignorable') {
      attrs[key] = [...new Set([attrs[key], val].filter(Boolean).join(' ').split(/\s+/u))].join(' ');
    }
  }
}

function registerType(sourceTypes, destTypes, name, output) {
  const part = (t, path) => children(t, 'Override').filter((n) =>
    resolvePart(main, n.attributes.PartName) === path);
  const extension = posix.extname(name).slice(1).toLowerCase();
  const fallback = (t) => children(t, 'Default').filter((n) => n.attributes.Extension.toLowerCase() === extension);
  const source = one(part(sourceTypes, name), name, true) ?? one(fallback(sourceTypes), name);
  const type = source.attributes.ContentType;
  if (!type) missing('Missing content type ' + name);
  const existing = one(part(destTypes, output), output, true);
  if (existing) missing('Unresolved target part ' + output);
  if (one(fallback(destTypes), extension, true)?.attributes.ContentType !== type)
    (destTypes.elements ??= []).push(node('Override', { PartName: '/' + encodePath(output), ContentType: type }));
  return type;
}

function relationships(files, owner) {
  const path = rels(owner);
  if (!Object.hasOwn(files, path)) return node('Relationships', { xmlns: relationNamespace });
  const root = parse(files, path);
  if (root.name !== 'Relationships') missing('Invalid package relationships in ' + path);
  return root;
}

function unique(prefix, used) {
  let i = 1;
  while (used.has(prefix + i)) i++;
  return prefix + i;
}

// A DOCX relationship ID is scoped to its owning part. New parts can retain all
// local IDs, but a shared owner (document, notes or numbering) needs a fresh ID.
function copyGraph(source, destination) {
  const copied = new Map(), changedLinks = new Map();
  const reserved = new Set(Object.keys(destination.files).map((s) => s.toLowerCase()));
  const srcTypes = parse(source.files, types), dstTypes = parse(destination.files, types);
  if ([srcTypes, dstTypes].some((n) => n.name !== 'Types')) missing('Invalid content type manifest.');
  function finish() {
    if (changedLinks.size && !children(dstTypes, 'Default').some((n) => n.attributes.Extension === 'rels'))
      (dstTypes.elements ??= []).push(node('Default', { Extension: 'rels', ContentType: 'application/vnd.openxmlformats-package.relationships+xml' }));
    for (const [name, root] of changedLinks) destination.files[name] = serialize(root);
    if (changedLinks.size) destination.files[types] = serialize(dstTypes);
  }
  function allocate(name) {
    if (!Object.hasOwn(source.files, name)) missing('Missing related part ' + name);
    const { dir, ext, name: stem } = posix.parse(name);
    let path = name, i = 0;
    while (reserved.has(path.toLowerCase()) || reserved.has(rels(path).toLowerCase()))
      path = posix.join(dir, stem + '-verse' + (++i) + ext);
    reserved.add(path.toLowerCase());
    const type = registerType(srcTypes, dstTypes, name, path);
    return { path, type };
  }

  function redirect(owner, targetOwner, relation) {
    const { Target, Type, TargetMode } = relation.attributes;
    if (!Target || !Type) missing('Incomplete relationship in ' + owner);
    if (TargetMode === 'External') return Target;
    if (TargetMode && TargetMode !== 'Internal') missing('Invalid relationship mode.');
    const name = resolvePart(owner, Target);
    if (!copied.has(name)) {
      if (name === main || name === types || name.endsWith('.rels')) unsupported('Unexpected package back-reference.');
      const { path, type } = allocate(name);
      copied.set(name, path);
      destination.files[path] = source.files[name];
      const links = relationships(source.files, name);
      const seen = new Set();
      for (const link of children(links, 'Relationship')) {
        const id = link.attributes.Id;
        if (!id || seen.has(id)) missing('Duplicate or empty relationship ID in ' + name);
        seen.add(id);
        link.attributes.Target = redirect(name, path, link);
      }
      if (seen.size) destination.files[rels(path)] = serialize(links);
      if (type.endsWith('+xml') || type === 'application/xml') {
        visit(parse(source.files, name), (n) => {
          for (const [key, id] of Object.entries(n.attributes ?? {}))
            if (isRelationship(key) && !seen.has(id)) missing('Missing relationship in ' + name);
        });
      }
    }
    return encodePath(posix.relative(posix.dirname(targetOwner), copied.get(name))) + Target.slice(Target.split('#')[0].length);
  }

  function owner(from, to) {
    const src = children(relationships(source.files, from), 'Relationship');
    const byId = new Map();
    for (const link of src) {
      const id = link.attributes?.Id;
      if (!id || byId.has(id)) missing('Duplicate or empty relationship ID in ' + from);
      byId.set(id, link);
    }
    const dst = relationships(destination.files, to);
    const mappings = new Map();
    const used = new Set();
    for (const link of children(dst, 'Relationship')) {
      const id = link.attributes?.Id;
      if (!id || used.has(id)) missing('Duplicate or empty relationship ID in ' + to);
      used.add(id);
    }
    let nextId = 0;
    function add(relation, target) {
      let Id;
      do { Id = 'rId' + (++nextId); } while (used.has(Id));
      used.add(Id);
      (dst.elements ??= []).push(node('Relationship', { ...relation.attributes, Target: target, Id }));
      changedLinks.set(rels(to), dst);
      return Id;
    }
    function migrate(id) {
      if (!mappings.has(id)) {
        const rel = byId.get(id);
        if (!rel) missing('Missing relationship ' + from + '#' + id);
        mappings.set(id, add(rel, redirect(from, to, rel)));
      }
      return mappings.get(id);
    }
    return { src, dst, add, migrate };
  }
  return { allocate, owner, finish };
}

function visit(root, callback) {
  callback(root);
  for (const n of children(root)) visit(n, callback);
}

const isRelationship = (key) => key.startsWith('r:') || key === 'o:relid';
const records = {
  style: ['styles', 'styleId'], num: ['numbering', 'numId'], abstractNum: ['numbering', 'abstractNumId'],
  numPicBullet: ['numbering', 'numPicBulletId'], footnote: ['footnotes', 'id'], endnote: ['endnotes', 'id'],
  comment: ['comments', 'id'],
};
const references = {
  pStyle: 'style', rStyle: 'style', tblStyle: 'style', basedOn: 'style', link: 'style', next: 'style',
  numStyleLink: 'style', styleLink: 'style', numId: 'num', abstractNumId: 'abstractNum', lvlPicBulletId: 'numPicBullet',
  footnoteReference: 'footnote', endnoteReference: 'endnote', commentRangeStart: 'comment', commentRangeEnd: 'comment',
  commentReference: 'comment',
};

function insertRecord(root, record) {
  const order = ['w:numPicBullet', 'w:abstractNum', 'w:num', 'w:numIdMacAtCleanup'];
  const nodes = root.elements ??= [];
  const next = nodes.findIndex((n) => order.indexOf(n.name) > order.indexOf(record.name));
  nodes.splice(next < 0 ? nodes.length : next, 0, record);
}

function moveThreadData(comments, part, migrateRecord, migrate, moved) {
  const same = (n, key, value) => attr(n, key)?.toUpperCase() === value;
  function setId(record, field, value) {
    const key = one(Object.keys(record.attributes).filter((k) => k.split(':').at(-1) === field), field);
    record.attributes[key] = value;
  }
  function add(table, source) {
    const copy = structuredClone(source);
    (table.dst.elements ??= []).push(copy);
    migrate(copy, table.owner);
    return copy;
  }
  const extended = part('commentsExtended', true);
  const ext = children(extended?.src, 'commentEx');
  const records = children(comments.src, 'comment');
  // Replies do not need a separate anchor in the document. Follow the
  // selected threads before translating their paragraph and durable IDs.
  const replies = ext.filter((e) => attr(e, 'paraIdParent'));
  for (const [id] of moved) {
    for (const reply of replies.filter((e) => same(e, 'paraIdParent', id))) {
      const ref = attr(reply, 'paraId')?.toUpperCase();
      const comment = one(records.filter((c) => descendants(c, 'p').some((p) => same(p, 'paraId', ref))), 'comment reply');
      migrateRecord('comment', attr(comment, 'id'));
    }
  }
  const ids = part('commentsIds', true);
  const details = ids && part('commentsExtensible', true);
  const used = new Set([...children(ids?.dst, 'commentId'), ...children(details?.dst, 'commentExtensible')]
    .map((n) => attr(n, 'durableId')?.toUpperCase()));
  let counter = 0;
  for (const [id, mapped] of moved) {
    const e = one(ext.filter((n) => same(n, 'paraId', id)), 'comment extension', true);
    if (e) {
      const copy = add(extended, e);
      setId(copy, 'paraId', mapped);
      const parent = attr(e, 'paraIdParent')?.toUpperCase();
      if (parent) {
        if (!moved.has(parent)) missing('Comment parent outside the selected thread.');
        setId(copy, 'paraIdParent', moved.get(parent));
      }
    }
    const identity = one(children(ids?.src, 'commentId').filter((n) => same(n, 'paraId', id)), 'comment identity', true);
    if (!identity) continue;
    const original = attr(identity, 'durableId')?.toUpperCase();
    if (!original) missing('Missing comment durable ID.');
    let target = original;
    while (used.has(target)) target = (++counter).toString(16).padStart(8, '0').toUpperCase();
    used.add(target);
    const copy = add(ids, identity);
    setId(copy, 'paraId', mapped);
    setId(copy, 'durableId', target);
    const detail = one(children(details?.src, 'commentExtensible').filter((n) => same(n, 'durableId', original)), 'comment details', true);
    if (detail) setId(add(details, detail), 'durableId', target);
  }
}

export function importFragmentParts(source, destination, nodes) {
  const graph = copyGraph(source, destination);
  const document = graph.owner(main, main);
  const tables = new Map();
  const recordsById = new Map();
  const paraIds = new Set();
  function remember(root) {
    for (const p of descendants(root, 'p')) if (attr(p, 'paraId')) paraIds.add(attr(p, 'paraId').toUpperCase());
  }
  remember(destination.root);
  remember({ elements: nodes });
  mergeNamespaces(source.root, destination.root);

  function part(kind, optional = false) {
    if (tables.has(kind)) return tables.get(kind);
    const named = (r) => r.attributes.Type?.endsWith('/' + kind);
    const link = one(document.src.filter(named), kind + ' relationship', optional);
    if (!link) return;
    const existing = one(children(document.dst, 'Relationship').filter(named), kind + ' relationship', true);
    if ([link, existing].some((r) => r?.attributes.TargetMode === 'External')) unsupported('External ' + kind + ' part.');
    const from = resolvePart(main, link.attributes.Target);
    const src = parse(source.files, from);
    const path = existing ? resolvePart(main, existing.attributes.Target) : graph.allocate(from).path;
    const dst = existing ? parse(destination.files, path) : node(src.name, { ...src.attributes });
    if (src.name !== dst.name || src.name.split(':').at(-1) !== (kind === 'commentsExtended' ? 'commentsEx' : kind)) missing('Invalid ' + kind + ' part.');
    if (!existing) document.add(link, encodePath(posix.relative('word', path)));
    mergeNamespaces(src, dst);
    const table = { src, dst, path, owner: graph.owner(from, path) };
    tables.set(kind, table);
    remember(dst);
    if (!existing && ['footnotes', 'endnotes'].includes(kind)) {
      for (const separator of children(src).filter((n) => ['separator', 'continuationSeparator', 'continuationNotice'].includes(attr(n, 'type'))))
        migrateRecord(kind.slice(0, -1), attr(separator, 'id'));
    }
    return table;
  }

  // Only share a style if the entire style dependency chain agrees. A matching
  // style ID alone says nothing about the target template's fonts or numbering.
  function equivalent(record, table, seen = new Set()) {
    const id = attr(record, 'styleId');
    if (seen.has(id)) return true;
    seen.add(id);
    const existing = one(children(table.dst, 'style').filter((n) => attr(n, 'styleId') === id), 'destination style ' + id, true);
    if (!existing || serializeXml({ elements: [existing] }) !== serializeXml({ elements: [record] })) return false;
    let same = true;
    visit(record, (n) => {
      if (!same) return;
      if (n.name === 'w:numId' || Object.keys(n.attributes ?? {}).some(isRelationship)) same = false;
      if (n.name.startsWith('w:') && references[n.name.slice(2)] === 'style') {
        const dependency = one(children(table.src, 'style').filter((s) => attr(s, 'styleId') === attr(n, 'val')), 'style reference');
        same = equivalent(dependency, table, seen);
      }
    });
    return same;
  }

  const moved = new Map();
  let paraCounter = 0;
  function moveParagraphIds(record) {
    for (const p of descendants(record, 'p')) {
      if (!p.attributes?.['w14:paraId']) continue;
      const original = p.attributes['w14:paraId'].toUpperCase();
      let id = original;
      while (paraIds.has(id)) id = (++paraCounter).toString(16).toUpperCase().padStart(8, '0');
      paraIds.add(id);
      if (record.name === 'w:comment') {
        if (moved.has(original)) missing('Duplicate comment paragraph ID.');
        moved.set(original, id);
      }
      p.attributes['w14:paraId'] = id;
    }
  }

  function migrateRecord(kind, id) {
    if (kind === 'num' && id === '0') return id;
    if (!id || (kind !== 'style' && !/^-?\d+$/u.test(id))) missing('Invalid ID for ' + kind);
    const key = kind + '#' + id;
    if (recordsById.has(key)) return recordsById.get(key);
    const [group, field] = records[kind];
    const table = part(group);
    const matches = (n) => attr(n, field) === id;
    const original = one(children(table.src, kind).filter(matches), key);
    const targets = children(table.dst, kind);
    const collision = one(targets.filter(matches), 'destination ' + key, true);
    const copy = structuredClone(original);
    let mapped = id;
    if (kind === 'style') {
      if (collision && equivalent(original, table)) {
        recordsById.set(key, id);
        return id;
      }
      const name = child(copy, 'name');
      const label = attr(name, 'val');
      const names = new Set(targets.map((s) => attr(child(s, 'name'), 'val')?.toLowerCase()));
      if (collision) mapped = unique('VerseStyle', new Set(targets.map((s) => attr(s, field))));
      if (label && names.has(label.toLowerCase())) {
        name.attributes['w:val'] = unique(label.toLowerCase() + ' (copy) ', names);
        const heading = /^(?:heading|标题)\s*([1-9])$/iu.exec(label);
        if (heading && !child(child(copy, 'pPr'), 'outlineLvl')) {
          let props = child(copy, 'pPr');
          if (!props) {
            props = node('w:pPr', {});
            const run = child(copy, 'rPr');
            copy.elements.splice(run ? copy.elements.indexOf(run) : copy.elements.length, 0, props);
          }
          (props.elements ??= []).push(node('w:outlineLvl', { 'w:val': String(Number(heading[1]) - 1) }));
        }
      }
      if (targets.some((s) => attr(s, 'type') === attr(copy, 'type') && attr(s, 'default')))
        delete copy.attributes['w:default'];
    } else if (collision) {
      mapped = unique('', new Set(targets.map((n) => attr(n, field))));
    }
    recordsById.set(key, mapped);
    copy.attributes['w:' + field] = mapped;
    // Reserve before following links. Styles can link to one another or to
    // a numbering definition that in turn references the same style.
    insertRecord(table.dst, copy);
    if (field === 'id') moveParagraphIds(copy);
    migrate(copy, table.owner);
    return mapped;
  }

  function migrate(root, owner) {
    visit(root, (n) => {
      if (n.name === 'w:dataBinding' || n.name === 'w15:dataBinding')
        unsupported('A bound content control needs its custom XML data store.');
      if (n.name.startsWith('w:') && Object.hasOwn(references, n.name.slice(2))) {
        const kind = references[n.name.slice(2)];
        const key = records[kind][1] === 'id' ? 'w:id' : 'w:val';
        const value = migrateRecord(kind, n.attributes?.[key]);
        n.attributes[key] = value;
      }
      for (const [key, id] of Object.entries(n.attributes ?? {})) {
        if (isRelationship(key)) n.attributes[key] = owner.migrate(id);
      }
    });
  }
  for (const n of nodes) migrate(n, document);
  if (moved.size) moveThreadData(tables.get('comments'), part, migrateRecord, migrate, moved);
  graph.finish();
  for (const { path, dst } of tables.values()) destination.files[path] = serialize(dst);
}
