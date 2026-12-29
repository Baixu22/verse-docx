import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { strToU8, zipSync } from 'fflate';
import xml from 'xml-js';
import { structure } from '../src/docx-structure.mjs';
import { attr, children, descendants, textOf } from '../src/package-evidence.mjs';
import { importFragmentParts } from '../src/fragment-parts.mjs';
import { mergeSection } from '../src/section-edits.mjs';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const ns = 'xmlns:w="' + w + '" xmlns:r="' + r + '" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const rel = (id, type, target, mode = '') => '<Relationship Id="' + id + '" Type="' + r + '/' + type + '" Target="' + target + '"' + mode + '/>';
const links = (body) => '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + body + '</Relationships>';
const docLinks = 'word/_rels/document.xml.rels';
const part = (pkg, name) => children(xml.xml2js(new TextDecoder().decode(pkg.files[name])))[0];
const find = (root, name, id, key = 'id') => descendants(root, name).find((n) => attr(n, key) === id);
const first = (root, name, key = 'val') => attr(descendants(root, name)[0], key);

function make(body, relations = '', files = {}) {
  const shared = ['styles', 'numbering', 'comments', 'footnotes', 'endnotes', 'commentsExtended', 'commentsIds', 'commentsExtensible'].filter((name) => files['word/' + name + '.xml']);
  const content = (name) => '<Override PartName="/word/' + name +
    '.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.' + name + '+xml"/>';
  const all = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="png" ContentType="image/png"/><Default Extension="bin" ContentType="application/octet-stream"/>' +
      shared.map(content).join('') + '</Types>',
    'word/document.xml': '<w:document ' + ns + '><w:body>' + body + '</w:body></w:document>',
    [docLinks]: links(relations + shared.map((name) => rel(name, name, name + '.xml')).join('')),
    ...files,
  };
  return structure(zipSync(Object.fromEntries(Object.entries(all).map(([k, v]) => [k, strToU8(v)]))));
}

function transfer(src, dst, nodes = children(src.body)) {
  importFragmentParts(src, dst, nodes);
  (dst.body.elements ??= []).push(...nodes);
  return structure(dst.pack());
}

test('a copied chart retains its workbook and one shared image without replacing the destination media', () => {
  const src = make('<w:p><w:r><w:drawing r:id="c" r:embed="i"/></w:r><w:hyperlink r:id="h"/></w:p>',
    rel('c', 'chart', 'charts/chart.xml') + rel('i', 'image', 'media/a.png') +
    rel('h', 'hyperlink', 'https://example.org/?a=1&amp;b=2', ' TargetMode="External"') + rel('x', 'image', 'unused.png'), {
      'word/charts/chart.xml': '<chart xmlns:r="' + r + '" r:id="sheet" r:embed="pic"/>',
      'word/charts/_rels/chart.xml.rels': links(rel('sheet', 'package', '../embeddings/work%20book.bin') + rel('pic', 'image', '../media/a.png')),
      'word/embeddings/work book.bin': 'table',
      'word/media/a.png': 'source', 'word/unused.png': 'private',
    });
  const dst = make('<w:p><w:r><w:drawing r:embed="rId1"/></w:r></w:p>', rel('rId1', 'image', 'media/a.png'),
    { 'word/media/a.png': 'destination', 'word/charts/chart.xml': '<existing/>' });
  const saved = transfer(src, dst);
  const document = part(saved, docLinks);
  const [original, imported] = children(saved.body);
  const lookup = (owner, id) => find(owner, 'Relationship', id, 'Id').attributes;
  assert.equal(lookup(document, first(original, 'drawing', 'embed')).Target, 'media/a.png');
  const image = lookup(document, first(imported, 'drawing', 'embed')).Target;
  const chart = lookup(document, first(imported, 'drawing', 'id')).Target;
  assert.equal(new TextDecoder().decode(saved.files['word/' + image]), 'source');
  assert.equal(new TextDecoder().decode(saved.files['word/media/a.png']), 'destination');
  assert.equal(part(saved, 'word/charts/chart.xml').name, 'existing');
  const chartLinks = part(saved, 'word/charts/_rels/' + chart.slice(7) + '.rels');
  assert.equal(lookup(chartLinks, 'pic').Target, '../' + image);
  assert.equal(lookup(chartLinks, 'sheet').Target, '../embeddings/work%20book.bin');
  assert.equal(new TextDecoder().decode(saved.files['word/embeddings/work book.bin']), 'table');
  assert.equal(lookup(document, first(imported, 'hyperlink', 'id')).Target, 'https://example.org/?a=1&b=2');
  assert.equal(lookup(document, first(imported, 'hyperlink', 'id')).TargetMode, 'External');
  assert.equal(saved.files['word/unused.png'], undefined);
});

test('style and list collisions remap a cyclic dependency without changing the destination definition', () => {
  const styles = (font) => '<w:styles ' + ns + '><w:style w:styleId="Base"><w:name w:val="Base"/><w:rPr><w:sz w:val="' +
    font + '"/></w:rPr></w:style><w:style w:styleId="Title"><w:name w:val="Heading 1"/><w:basedOn w:val="Base"/>' +
    '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style></w:styles>';
  const lists = '<w:numbering ' + ns + '><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:pStyle w:val="Title"/>' +
    '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
  const sample = (font) => make('<w:p><w:pPr><w:pStyle w:val="Title"/><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:p>', '',
    { 'word/styles.xml': styles(font), 'word/numbering.xml': lists });
  const saved = transfer(sample(23), sample(26));
  const [original, imported] = children(saved.body);
  const defs = part(saved, 'word/styles.xml'), numbering = part(saved, 'word/numbering.xml');
  const title = find(defs, 'style', first(imported, 'pStyle'), 'styleId');
  assert.equal(first(original, 'pStyle'), 'Title');
  assert.equal(first(find(defs, 'style', 'Base', 'styleId'), 'sz'), '26');
  assert.equal(first(find(defs, 'style', first(title, 'basedOn'), 'styleId'), 'sz'), '23');
  assert.notEqual(first(title, 'numId'), '1');
  assert.equal(first(imported, 'numId'), first(title, 'numId'));
  const num = find(numbering, 'num', first(imported, 'numId'), 'numId');
  const abstract = find(numbering, 'abstractNum', first(num, 'abstractNumId'), 'abstractNumId');
  assert.equal(first(abstract, 'pStyle'), first(imported, 'pStyle'));
  assert.deepEqual(children(numbering).map((n) => n.name), ['w:abstractNum', 'w:abstractNum', 'w:num', 'w:num']);
  assert.equal(saved.level(imported), 1);
});

test('notes and comments copy only referenced records, with local links and disjoint paragraph IDs', () => {
  const records = (kind, text) => '<w:' + kind + 's ' + ns + '><w:' + kind + ' w:id="1"><w:p w14:paraId="00000001">' +
    '<w:r><w:t>' + text + '</w:t></w:r><w:hyperlink r:id="l"/></w:p></w:' + kind + '><w:' + kind +
    ' w:id="9"><w:p><w:r><w:t>private</w:t></w:r></w:p></w:' + kind + '></w:' + kind + 's>';
  const files = (text, kinds) => Object.fromEntries(kinds.flatMap((kind) => [
    ['word/' + kind + 's.xml', records(kind, text)],
    ['word/_rels/' + kind + 's.xml.rels', links(rel('l', 'hyperlink', 'https://example.org/' + text + '/' + kind, ' TargetMode="External"'))],
  ]));
  const kinds = ['footnote', 'endnote', 'comment'];
  const src = make('<w:p w14:paraId="00000002"><w:commentRangeStart w:id="1"/><w:r><w:footnoteReference w:id="1"/>' +
    '<w:endnoteReference w:id="1"/></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>', '', files('imported', kinds));
  const dst = make('<w:p w14:paraId="00000001"/>', '', files('original', ['comment']));
  const saved = transfer(src, dst);
  const ids = new Set(['00000001', '00000002']);
  for (const kind of kinds) {
    const name = kind + 's.xml';
    const record = find(part(saved, 'word/' + name), kind, first(saved.body, kind + 'Reference', 'id'));
    assert.equal(textOf(record), 'imported');
    const id = first(record, 'p', 'paraId');
    assert.equal(ids.has(id), false);
    ids.add(id);
    const link = find(part(saved, 'word/_rels/' + name + '.rels'), 'Relationship', first(record, 'hyperlink', 'id'), 'Id');
    assert.equal(attr(link, 'Target'), 'https://example.org/imported/' + kind);
    assert.ok(find(part(saved, '[Content_Types].xml'), 'Override', '/word/' + name, 'PartName'));
    if (kind !== 'comment') assert.equal(children(part(saved, 'word/' + name)).length, 1);
  }
  const commentId = first(saved.body, 'commentReference', 'id');
  assert.notEqual(commentId, '1');
  for (const kind of ['commentRangeStart', 'commentRangeEnd']) assert.equal(first(saved.body, kind, 'id'), commentId);
  assert.equal(textOf(find(part(saved, 'word/comments.xml'), 'comment', '1')), 'original');
});

test('incomplete dependencies fail before publishing a candidate', () => {
  const image = '<w:p><w:r><w:drawing r:embed="x"/></w:r></w:p>';
  const link = rel('x', 'image', 'media/test.png');
  for (const source of [
    make(image), make(image, link), make(image, link + link, { 'word/media/test.png': 'x' }),
    make(image, rel('x', 'image', '../../outside.xml')), make('<w:p><w:commentReference w:id="4"/></w:p>'),
    make('<w:p><w:pPr><w:pStyle w:val="Missing"/></w:pPr></w:p>'),
    make('<w:p><w:pPr><w:numPr><w:numId w:val="5"/></w:numPr></w:pPr></w:p>'),
  ]) assert.throws(() => transfer(source, make('<w:p/>')), { code: 'INCOMPLETE_PACKAGE' });
});

test('Word fixtures retain notes, lists, hyperlinks, images and charts on a second import', async () => {
  const fixture = async (name) => structure(await readFile(new URL('../../docs/public/fixtures/word-compatibility/' + name + '.docx', import.meta.url)));
  let dst = await fixture('1-01-bold-italic');
  for (const name of ['9-06-footnotes', '9-07-endnotes', '9-01-hyperlinks', '11-01-inline-images', '13-01-charts', '5-06-multilevel-lists']) {
    for (let i = 0; i < 2; i++) {
      const src = await fixture(name);
      dst = transfer(src, dst, children(src.body, 'p'));
    }
  }
  const types = children(part(dst, docLinks)).map((n) => attr(n, 'Type').split('/').at(-1));
  assert.ok(types.includes('hyperlink') && types.includes('image') && types.includes('chart'));
  for (const kind of ['footnote', 'endnote']) {
    const ids = descendants(dst.body, kind + 'Reference').map((n) => attr(n, 'id'));
    assert.equal(ids.length, new Set(ids).size);
    for (const id of ids) assert.ok(find(part(dst, 'word/' + kind + 's.xml'), kind, id));
  }
  assert.ok(descendants(dst.body, 'numId').length);
});

test('a selected comment carries its unanchored replies and modern metadata across ID collisions', () => {
  const files = (texts) => {
    const records = (fn) => texts.map((text, i) => fn('0000000' + (i + 1), text, i)).join('');
    const modern = (name, content) => '<x:' + name + ' xmlns:x="urn:test">' + content + '</x:' + name + '>';
    return {
      'word/comments.xml': '<w:comments ' + ns + '>' + records((id, text, i) =>
        '<w:comment w:id="' + (i + 1) + '"><w:p w14:paraId="' + id + '"><w:r><w:t>' + text + '</w:t></w:r></w:p></w:comment>') + '</w:comments>',
      'word/commentsExtended.xml': modern('commentsEx', records((id, _, i) =>
        '<x:commentEx x:paraId="' + id + '"' + (i === 1 ? ' x:paraIdParent="00000001"' : '') + '/>')),
      'word/commentsIds.xml': modern('commentsIds', records((id) => '<x:commentId x:paraId="' + id + '" x:durableId="' + id + '"/>')),
      'word/commentsExtensible.xml': modern('commentsExtensible', records((id, text) =>
        '<x:commentExtensible x:durableId="' + id + '" x:label="' + text + '"/>')),
    };
  };
  const anchor = '<w:p><w:r><w:commentReference w:id="1"/></w:r></w:p>';
  const dst = transfer(make(anchor, '', files(['question', 'reply', 'unrelated'])), make(anchor, '', files(['original'])));
  const [existing, imported] = children(dst.body);
  const comments = part(dst, 'word/comments.xml');
  const question = find(comments, 'comment', first(imported, 'commentReference', 'id'));
  const extensions = part(dst, 'word/commentsExtended.xml');
  const ids = part(dst, 'word/commentsIds.xml');
  const details = part(dst, 'word/commentsExtensible.xml');
  assert.equal(textOf(find(comments, 'comment', first(existing, 'commentReference', 'id'))), 'original');
  assert.equal(textOf(question), 'question');
  for (const p of [comments, extensions, ids, details]) assert.equal(children(p).length, 3);
  const replyId = attr(find(extensions, 'commentEx', first(question, 'p', 'paraId'), 'paraIdParent'), 'paraId');
  assert.equal(textOf(find(comments, 'p', replyId, 'paraId')), 'reply');
  const durable = attr(find(ids, 'commentId', replyId, 'paraId'), 'durableId');
  assert.equal(attr(find(details, 'commentExtensible', durable, 'durableId'), 'label'), 'reply');
});

test('copying one heading carries only its image and preserves destination relationships', () => {
  const heading = (label) => '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>' + label + '</w:t></w:r></w:p>';
  const image = (id) => '<w:p><w:r><w:drawing r:embed="' + id + '"/></w:r></w:p>';
  const src = make(heading('Selected') + image('rId1') + heading('Omitted') + image('rId2'),
    rel('rId1', 'image', 'media/one.png') + rel('rId2', 'image', 'media/two.png'),
    { 'word/media/one.png': 'selected', 'word/media/two.png': 'omitted' });
  const dst = make('<w:p w14:paraId="00000001"/>' + image('rId1'), rel('rId1', 'image', 'media/one.png'),
    { 'word/media/one.png': 'original' });
  const saved = structure(mergeSection(src.pack(), dst.pack(), {
    heading: 'Selected', target: { kind: 'block', nodeType: 'paragraph', nodeId: '00000001' },
  }));
  assert.equal(textOf(saved.body), 'Selected');
  assert.equal(saved.files['word/media/two.png'], undefined);
  const doc = part(saved, docLinks);
  const payloads = descendants(saved.body, 'drawing').map((n) => {
    const link = find(doc, 'Relationship', attr(n, 'embed'), 'Id');
    return new TextDecoder().decode(saved.files['word/' + attr(link, 'Target')]);
  });
  assert.deepEqual(payloads, ['selected', 'original']);
});
