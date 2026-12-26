// Regression checks for the named compatibility fixtures. The expectations belong to these files.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile, readdir } from 'node:fs/promises';

const [corpusFile, layoutFile] = process.argv.slice(2);
if (!corpusFile || !layoutFile) throw new Error('Usage: node thesis-check.mjs <corpus.jsonl> <layout.json>');
const corpus = (await readFile(corpusFile, 'utf8')).trim().split('\n').map(JSON.parse);
const { samples } = JSON.parse(await readFile(layoutFile, 'utf8'));
const fixtures = new URL('../../apps/docs/public/fixtures/word-compatibility/', import.meta.url);
const files = (await readdir(fixtures)).filter((file) => file.endsWith('.docx')).sort();
assert.deepEqual(corpus.map((doc) => doc.file).sort(), files, 'Missing or duplicate corpus entries');
for (const doc of corpus) {
  assert.equal(doc.error, undefined, doc.file);
  const bytes = await readFile(new URL(doc.file, fixtures));
  assert.equal(doc.sha256, createHash('sha256').update(bytes).digest('hex'), doc.file);
  const { matches, queryPages } = doc.textMatches;
  assert.equal(matches, queryPages.reduce((count, page) => count + page.returned, 0), doc.file);
}

function sample(prefix) {
  const doc = corpus.find((entry) => entry.file.startsWith(prefix + '-'));
  const data = samples[doc.file];
  assert.equal(data.sha256, doc.sha256, doc.file);
  assert.equal(data.word.pages.length, data.word.pageCount, doc.file);
  return { doc, ...data, renders: [data.word.pages, data.libreOffice] };
}

const style = sample('3-08');
const child = style.doc.topLevelParagraphStyles.find((s) => s.id === 'ChildStyle');
assert.equal(child.basedOn, 'BaseStyle');
assert.equal(child.fontSizePt, 14);
for (const pages of style.renders) {
  assert.ok(pages[0].fontsPt.some(([font, size]) => font.includes('Georgia') && size === 14));
}
assert.equal(sample('4-13').xml.docGrid[0].linePitch, '400');

for (const prefix of ['6-05', '6-06']) {
  const { word, xml, renders } = sample(prefix);
  const header = prefix === '6-05' ? ['Row', 'Description', 'Amount'] : ['Quarterly', 'Row', 'Description', 'Amount'];
  assert.deepEqual(xml.markedRows, prefix === '6-05' ? [1] : [1, 2, 12]);
  assert.deepEqual(word.headingRows, xml.markedRows);
  for (const pages of renders) {
    assert.ok(pages.length >= 2, prefix);
    for (const page of pages) assert.deepEqual(page.headerPt.map(([token]) => token), header, prefix);
    const expected = Array.from({ length: 40 }, (_, i) => '$' + (i + 1) * 10 + '.00');
    assert.deepEqual(pages.flatMap((page) => page.amounts), expected, prefix);
  }
}

const setup = sample('7-08');
for (const pages of setup.renders) {
  assert.equal(pages.length, setup.doc.sections.length);
  pages.forEach(({ sizePt }, i) => {
    const { width, height } = setup.doc.sections[i].pageSetup;
    assert.ok(Math.abs(width * 72 - sizePt[0]) < 0.5 && Math.abs(height * 72 - sizePt[1]) < 0.5);
  });
}
for (const pages of sample('8-07').renders) {
  assert.deepEqual(pages.map((p) => p.footer.at(-1)), ['i', 'B', '5', '六']);
}

const ref = sample('9-04');
const field = ref.doc.referenceFields.find((item) => item.type === 'PAGEREF');
assert.equal(field.target, '_Ref100000002');
assert.equal(field.bookmarkListed, true);
const [cached] = ref.doc.cachedPageRefs;
assert.equal(cached.block, field.block);
assert.equal(cached.result, String(ref.word.bookmarkPrintedPageNumber));
assert.deepEqual(ref.word.pageRef, [cached.result]);
for (const pages of ref.renders) {
  assert.ok(pages[0].lines.some((line) => line.includes('phrase is on page ' + cached.result + '.')));
  assert.ok(pages[ref.word.bookmarkPhysicalPage - 1].lines.some((line) => line.includes('the bookmarked phrase')));
}

const toc = sample('9-05');
assert.equal(toc.doc.toc[0].entryCount, 5);
for (const pages of toc.renders) {
  for (const title of ['Introduction', 'Background', 'Scope', 'Limits']) {
    const line = pages[0].lines.find((text) => text.startsWith(title));
    const number = Number(line.trim().match(/\d+$/)?.[0]);
    assert.ok(pages[number - 1]?.lines.some((text) => text.trim() === title), title);
  }
}

const runs = corpus.flatMap((doc) => doc.textMatches.runs);
const unresolved = corpus.filter((doc) => doc.textMatches.queryPages.some((p) => p.effectiveResolved !== true));
console.log(JSON.stringify({
  fixtures: corpus.length,
  layoutFixturesChecked: 8,
  runs: runs.length,
  documentsWithIncompleteStyleQueries: unresolved.length,
  runsMissingSize: runs.filter((run) => run.effectiveSizePt == null).length,
  tables: corpus.reduce((n, doc) => n + doc.topLevelTables.length, 0),
  cachedPageRefs: corpus.reduce((n, doc) => n + (doc.cachedPageRefs?.length ?? 0), 0),
}, null, 2));
