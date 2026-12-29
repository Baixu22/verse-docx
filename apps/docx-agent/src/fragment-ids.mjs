import { fail } from './contracts.mjs';
import { attr, child, children, descendants } from './package-evidence.mjs';
import { scanFields } from './field-structure.mjs';

const invalid = (message) => fail('INCOMPLETE_FRAGMENT', message);
const lower = (value) => value?.toLowerCase();
const key = (node) => attr(node, 'id');
const hex = (value) => value.toString(16).toUpperCase().padStart(8, '0');

function allocator(existing) {
  const used = new Set(existing);
  let n = 0;
  return (format = String) => {
    while (used.has(format(++n))) {}
    const value = format(n);
    used.add(value);
    return value;
  };
}

function remapBookmarks(fragment, body, scan) {
  const existing = descendants(body, 'bookmarkStart');
  const names = new Map();
  for (const bookmark of existing) {
    const name = lower(attr(bookmark, 'name'));
    names.set(name, (names.get(name) ?? 0) + 1);
  }
  const newId = allocator(existing.map(key));
  const pair = new Map(), rename = new Map();
  const starts = descendants(fragment, 'bookmarkStart');
  const reserved = new Set([...names.keys(), ...starts.map((n) => lower(attr(n, 'name')))]);
  for (const start of starts) {
    const id = key(start), original = attr(start, 'name');
    if (!id || !original || rename.has(lower(original)) || pair.has(id)) invalid('Ambiguous source bookmark.');
    let name = original;
    if (names.has(lower(name))) {
      let index = 0;
      do { name = original.slice(0, 30) + '_v' + (++index); } while (reserved.has(lower(name)));
    }
    reserved.add(lower(name));
    rename.set(lower(original), name);
    start.attributes['w:name'] = name;
    pair.set(id, start.attributes['w:id'] = newId());
  }
  for (const end of descendants(fragment, 'bookmarkEnd')) {
    const id = key(end);
    if (!pair.has(id)) invalid('Bookmark crosses the selected boundary.');
    end.attributes['w:id'] = pair.get(id);
    pair.delete(id);
  }
  if (pair.size) invalid('Bookmark crosses the selected boundary.');
  const resolve = (target) => {
    if (rename.has(lower(target))) return rename.get(lower(target));
    if (names.get(lower(target)) !== 1) invalid('Missing or ambiguous bookmark outside the section: ' + target);
    return target;
  };
  for (const link of descendants(fragment, 'hyperlink')) {
    const target = attr(link, 'anchor');
    if (target && !link.attributes['r:id']) link.attributes['w:anchor'] = resolve(target);
  }
  for (const field of scan.fields) {
    // Preserve switches, quoting, spaces and unrelated instructions.
    const code = field.code.replace(/^(\s*(?:(?:REF|PAGEREF|NOTEREF)\s+|HYPERLINK\s+\\l\s+|TOC\b.*?\\b\s+))(?:"([^"]+)"|([^\s"\\]+))/iu,
      (all, prefix, quoted, plain) => prefix + (quoted ? '"' + resolve(quoted) + '"' : resolve(plain)));
    if (code === field.code) continue;
    if (field.simple) field.node.attributes['w:instr'] = code;
    else field.instructions.forEach((run, index) => {
      run.attributes = { ...run.attributes, 'xml:space': 'preserve' };
      run.elements = [{ type: 'text', text: index ? '' : code }];
    });
  }
}

const revision = /^w:(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|[a-zA-Z]+Change)$/u;
const range = /^w:(moveFromRange|moveToRange|perm|customXml\w+Range)(Start|End)$/u;
function walk(node, fn) {
  fn(node);
  for (const c of children(node)) walk(c, fn);
}

export function remapFragmentIds(nodes, destination) {
  const fragment = { elements: nodes };
  const scan = scanFields(fragment);
  if (!scan.balanced) invalid('A field crosses the selected boundary.');
  remapBookmarks(fragment, destination.body, scan);
  const ids = [], hexIds = [], ranges = new Map();
  walk(destination.root, (node) => {
    ids.push(key(node), attr(child(node, 'id'), 'val'));
    for (const name of ['w14:paraId', 'w14:textId', 'wp14:anchorId', 'wp14:editId']) hexIds.push(node.attributes?.[name]);
  });
  const fresh = allocator(ids), freshHex = allocator(hexIds);
  walk(fragment, (node) => {
    for (const name of ['w14:paraId', 'w14:textId', 'wp14:anchorId', 'wp14:editId']) {
      if (node.attributes?.[name] !== undefined) node.attributes[name] = freshHex(hex);
    }
    if (node.name === 'w:p' && destination.root.attributes?.['xmlns:w14'] && !node.attributes?.['w14:paraId'])
      (node.attributes ??= {})['w14:paraId'] = freshHex(hex);
    if (node.name === 'wp:docPr' || node.name === 'pic:cNvPr') (node.attributes ??= {}).id = fresh();
    if (node.name === 'w:sdtPr' && child(node, 'id')) child(node, 'id').attributes['w:val'] = fresh();
    if (revision.test(node.name) && key(node) != null) node.attributes['w:id'] = fresh();
    const match = range.exec(node.name);
    if (match) {
      const id = match[1] + '/' + key(node);
      if (match[2] === 'Start' && !ranges.has(id)) ranges.set(id, fresh());
      else if (match[2] !== 'End' || !ranges.has(id)) invalid('Unpaired review or permission range.');
      node.attributes['w:id'] = ranges.get(id);
      if (match[2] === 'End') ranges.delete(id);
    }
  });
  if (ranges.size) invalid('Review or permission range crosses the selected boundary.');
}
