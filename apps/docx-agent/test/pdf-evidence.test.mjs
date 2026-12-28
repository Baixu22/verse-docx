import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { runFile } from '../src/index.mjs';
import { runLocal } from '../src/local.mjs';
import { fingerprint } from '../src/render-scope.mjs';

test('LibreOffice stabilizes a hyperlinked TOC and verifies the saved candidate', {
  skip: !process.env.VERSE_TEST_LIBREOFFICE, timeout: 540000,
}, async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'verse-libreoffice-'));
  t.after(() => rm(dir, { recursive: true, force: true, maxRetries: 3 }));
  const draft = join(dir, 'draft.docx'), output = join(dir, 'final.docx');
  const { version } = await runFile(null, 'edit', { version: 'new', output: draft,
    steps: [{ op: 'verse.compose', args: { blocks: [
      { kind: 'paragraph', text: '目录' },
      { kind: 'heading', text: '第一章 Introduction', level: 1 },
      { kind: 'paragraph', text: 'This chapter has several pages. '.repeat(320) },
      { kind: 'heading', text: '第二章 Method', level: 1 },
    ] } }], after: [{ op: 'verse.find', args: { text: '目录' }, path: 'total', expect: 1 }] });
  const result = await runFile(draft, 'edit', { version, output,
    finalize: { tocPageNumbers: true, engine: 'libreoffice', maxPasses: 5, rebuild: { title: '目录', tabPosition: 8300 } },
    after: [{ op: 'verse.acceptance', path: 'ok', expect: true,
      args: { rules: [{ id: 'toc', kind: 'toc', args: { minEntries: 2, verifyPageTargets: true } }] } }] });
  assert.ok(result.checks.ok);
  const summary = result.finalization.tocPageNumbers;
  assert.equal(summary.engine, 'libreoffice');
  assert.ok(summary.passes >= 2 && summary.updated > 0);
  assert.equal(summary.sourceSha256, await fingerprint(output));
  assert.equal(version, await fingerprint(draft));
});

test('paired PDF checks physical pages and printed footers, refusing either stale digest',
  { skip: !process.env.VERSE_TEST_PDF }, async (t) => {
    const dir = await mkdtemp(join(tmpdir(), 'verse-pair-'));
    t.after(() => rm(dir, { recursive: true, force: true, maxRetries: 3 }));
    const source = join(dir, 'paper.docx'), path = join(dir, 'proof.pdf');
    execFileSync(process.env.VERSE_PYTHON ?? (process.platform === 'win32' ? 'python' : 'python3'),
      ['-X', 'utf8', '-B', '-c', `
import sys, fitz
from docx import Document
doc = Document()
with fitz.open() as pdf:
    for i in range(1, 4):
        title = "Cover" if i == 1 else f"Chapter {i}"
        if i > 1:
            doc.add_page_break()
        doc.add_heading(title, level=1)
        page = pdf.new_page()
        page.insert_text((72, 72), title)
        if i > 1:
            page.insert_text((295, page.rect.height - 28), str(i))
    pdf.save(sys.argv[2])
doc.save(sys.argv[1])`, source, path], { windowsHide: true });
    const sourceSha256 = await fingerprint(source), sha256 = await fingerprint(path);
    const args = (overrides) => ({ engine: 'pdf', pdf: { path, sourceSha256, sha256, ...overrides } });
    const rules = [
      { id: 'pages', kind: 'pagination', args: { pageCount: 3, pageOf: [{ text: 'Chapter 3', page: 3 }] } },
      { id: 'footer', kind: 'footerPageNumbers', args: { firstPage: 2, blankBefore: true, start: 2 } },
    ];
    const { result } = await runLocal(source, 'read', { op: 'verse.acceptance', args: { ...args(), rules } });
    assert.ok(result.ok, JSON.stringify(result));
    for (const key of ['sha256', 'sourceSha256'])
      await assert.rejects(runLocal(source, 'read', { op: 'verse.render', args: args({ [key]: '0'.repeat(64) }) }),
        { code: 'STALE_PDF' });
  });
