import assert from 'node:assert/strict';
import test from 'node:test';
import { access, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { runFile } from '../src/index.mjs';
import { tools } from '../src/contracts.mjs';
import { fingerprint } from '../src/render-scope.mjs';
import { refreshToc } from '../src/toc-refresh.mjs';

const main = 'word/document.xml';
const field = (code, result, lock = '') => '<w:fldChar w:fldCharType="begin" ' + lock + '/><w:instrText>' + code +
  '</w:instrText><w:fldChar w:fldCharType="separate"/>' + result + '<w:fldChar w:fldCharType="end"/>';
const title = '<w:t>Abstract</w:t>';
const page = (text, lock) => field(' PAGEREF "Title" \\h ', '<w:t xml:space="preserve"> ' + text + ' </w:t>', lock);
const body = (number, lock) => '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:t>i</w:t>' + field('TOC \\h', title + '<w:tab/>' + page(number, lock)) + title + page('i') + '</w:document>';

async function folder(t) {
  const dir = await mkdtemp(join(tmpdir(), 'verse-toc-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  return dir;
}

// 使用最小文档包和固定分页证据，不依赖 Word 即可检查写入边界。
async function candidate(t, lock) {
  const file = join(await folder(t), 'candidate.docx');
  await writeFile(file, zipSync({ [main]: strToU8(body('i', lock)), 'word/media/example.bin': Uint8Array.of(4, 5, 6) }));
  return file;
}
const layout = (pageNumber, adjustedPage, patch) => (file, sourceSha256) => ({
  sourceSha256, exact: true, pdf: { pages: 12, sha256: 'test' },
  bookmarks: [{ name: 'Title', story: '1', start: 120, paragraphIndex: 5, page: 10, adjustedPage }],
  paragraphs: [{ paragraphIndex: 5, text: 'Abstract', outlineLevel: 1 }],
  toc: [{ index: 1, start: 1, end: 100, entries: [{ index: 1, targets: ['title'], text: 'Abstract', pageNumber }] }],
  ...patch,
});

test('refresh uses adjusted section numbering, changes only TOC results and rechecks layout', async (t) => {
  const file = await candidate(t);
  const passes = [layout('i', 4), layout('iv', 5), layout('v', 5)];
  const result = await refreshToc(file, (...args) => passes.shift()(...args));
  assert.equal(result.passes, 3);
  assert.equal(result.updated, 2);
  assert.equal(result.sourceSha256, await fingerprint(file));
  const parts = unzipSync(await readFile(file));
  assert.equal(strFromU8(parts[main]), body('v'));
  assert.deepEqual(parts['word/media/example.bin'], Uint8Array.of(4, 5, 6));
  const repeated = await refreshToc(file, layout('v', 5));
  assert.equal(repeated.updated, 0);
  assert.equal(await fingerprint(file), result.sourceSha256);
});

test('missing or conflicting evidence and locked results cannot mutate a candidate', async (t) => {
  const file = await candidate(t);
  const original = await fingerprint(file);
  const check = (paginate, code) => assert.rejects(refreshToc(file, paginate), { code });
  await check(layout('i', 4, { exact: false }), 'INCOMPLETE_RENDER');
  await check(layout('i', 4, { sourceSha256: 'old' }), 'INCOMPLETE_RENDER');
  await check(layout('i', 4, { toc: [] }), 'TOC_UNVERIFIED');
  await check(layout('i', 4, { bookmarks: [] }), 'TOC_UNVERIFIED');
  await check(layout('i', 4, { paragraphs: [{ paragraphIndex: 5, text: 'Other', outlineLevel: 1 }] }), 'TOC_UNVERIFIED');
  await check(layout('iv', 4), 'TOC_CACHE_UNSUPPORTED');
  const locked = await candidate(t, 'w:fldLock="true"');
  await assert.rejects(refreshToc(locked, layout('i', 4)), { code: 'TOC_CACHE_UNSUPPORTED' });
  assert.equal(await fingerprint(file), original);
});

test('bounded retries discard partial results on a lost renderer or oscillating pagination', async (t) => {
  const file = await candidate(t);
  const original = await fingerprint(file);
  const unavailable = () => { throw Object.assign(new Error('No Word'), { code: 'RENDERER_UNAVAILABLE' }); };
  for (const [passes, code] of [
    [[layout('i', 4), unavailable], 'RENDERER_UNAVAILABLE'],
    [[layout('i', 4), layout('iv', 1), layout('i', 4)], 'TOC_NOT_CONVERGED'],
  ]) {
    await assert.rejects(refreshToc(file, (...args) => passes.shift()(...args)), { code });
    assert.equal(passes.length, 0);
    assert.equal(await fingerprint(file), original);
  }
});

const finalize = { tocPageNumbers: true };
const exactTOC = { op: 'verse.acceptance', args: {
  evidenceMode: 'full',
  rules: [{ id: 'toc', kind: 'toc', args: { required: true, minEntries: 9, verifyPageTargets: true } }],
} };
const after = [{ ...exactTOC, path: 'ok', expect: true }];

test('the file edit contract allows TOC finalization alone and rejects unbound receipts', () => {
  const contract = tools.edit[1];
  const request = { version: 'v', finalize, after };
  assert.ok(contract.safeParse(request).success);
  assert.ok(!contract.safeParse({ ...request, finalize: undefined }).success);
  assert.ok(!contract.safeParse({ ...request, finalize: { tocPageNumbers: false } }).success);
  assert.ok(!contract.safeParse({ ...request, confirmImpact: 'a'.repeat(64) }).success);
  assert.ok(!contract.safeParse({ ...request, after: [{ ...after[0], bind: { includeEvidence: '0.x' } }] }).success);
});

for (const engine of ['word', 'libreoffice']) test('file finalization repairs nine native TOC targets with ' + engine, {
  skip: !(engine === 'word' ? process.env.VERSE_TEST_WORD : process.env.VERSE_TEST_LIBREOFFICE), timeout: 540000,
}, async (t) => {
  const query = { ...exactTOC, args: { ...exactTOC.args, engine } };
  const dir = await folder(t);
  const source = join(dir, 'draft.docx');
  const file = join(dir, 'corrected.docx');
  const headings = ['摘要', 'Abstract', '方法', '样本', '结果', '结论', '参考文献', '附录A', '致谢'];
  const steps = headings.map((text) => ({ op: 'create.heading', args: { level: 1, text } }));
  steps.splice(5, 0, { op: 'create.paragraph', args: { text: '模拟样本记录。'.repeat(840) } });
  steps.push({ op: 'create.tableOfContents', args: { at: { kind: 'documentStart' } } });
  const { version } = await runFile(null, 'edit', {
    version: 'new', output: source, steps, after: [{ op: 'verse.toc', path: 'total', expect: 1 }],
  });
  const request = { version, finalize: { ...finalize, engine }, output: file, after };
  const stale = await runFile(source, 'read', query);
  assert.ok(stale.result.results[0].evidence.entries.some((row) => row.pageMatch === false));
  await assert.rejects(runFile(source, 'edit', { ...request, version: 'stale' }), { code: 'STALE_SOURCE' });
  await assert.rejects(access(file), { code: 'ENOENT' });
  const { finalization: { tocPageNumbers: result }, checks, applied, version: savedVersion } =
    await runFile(source, 'edit', request);
  assert.ok(checks.ok);
  assert.deepEqual(applied, []);
  assert.equal(savedVersion, result.sourceSha256);
  assert.equal(result.entryCount, 9);
  assert.ok(result.pdf.pages > 1);
  const read = await runFile(file, 'read', query);
  assert.equal(read.version, result.sourceSha256);
  assert.equal(read.result.ok, true, JSON.stringify(read.result));
  assert.deepEqual(read.result.results[0].evidence.entries.map((row) => row.text), headings);
  const partSet = async (path) => {
    const parts = unzipSync(await readFile(path));
    delete parts[main];
    return parts;
  };
  assert.deepEqual(await partSet(file), await partSet(source));
  assert.equal(await fingerprint(source), version);
});
