import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import xml from 'xml-js';
import { pdfEvidence } from '../src/pdf-renderer.mjs';
import { runLocal } from '../src/local.mjs';
import { fingerprint } from '../src/render-scope.mjs';
import { attachPdfLayout } from '../src/pdf-layout.mjs';
import { checkPaginationLayout } from '../src/pagination-layout.mjs';
import { child } from '../src/package-evidence.mjs';

test('PDF layout requires a complete boundary row and a physical header above each page of data', () => {
  const row = (value, header = '') => '<w:tr>' + header + '<w:tc><w:p><w:r><w:t>' + value + '</w:t></w:r></w:p></w:tc></w:tr>';
  const document = xml.xml2js('<w:document><w:body><w:tbl>' +
    row('Pressure', '<w:trPr><w:tblHeader/></w:trPr>') + row('Sample A') + row('Sample B') +
    '</w:tbl><w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:p><w:r><w:t>Results</w:t></w:r></w:p>' +
    '<w:sectPr/></w:body></w:document>').elements[0];
  const pkg = { missing: [], sourceSha256: 'v1', parts: new Map([['word/document.xml', document]]) };
  const manifest = { sourceSha256: 'v1', exact: true, engine: 'pdf', pdf: { pages: 3 }, blocks: { items: [] },
    paragraphs: [{ paragraphIndex: 2, page: 1, topPt: 260 }, { paragraphIndex: 3, page: 2, topPt: 110 }] };
  const rule = { kind: 'paginationLayout', args: { tables: [{ tableOrdinal: 0, spansPages: true, repeatHeaderWhenSplit: true }],
    sections: [{ sectionIndex: 1, startPage: 3 }] } };
  const check = (continuation) => {
    attachPdfLayout(manifest, { body: child(document, 'body') }, { lines: [
      { text: 'Pressure', page: 1, leftPt: 70, topPt: 210 },
      ...(continuation ? [{ text: 'Pressure', page: 2, leftPt: 70, topPt: continuation }] : []),
    ] });
    return checkPaginationLayout(rule, manifest, pkg).evidence.checks.map((c) => c.status);
  };
  assert.deepEqual(check(70), ['passed', 'unknown']);
  manifest.paragraphs.push({ paragraphIndex: 5, page: 3 });
  assert.deepEqual(check(70), ['passed', 'passed']);
  assert.deepEqual(check(130), ['unknown', 'passed']);
  assert.deepEqual(check(), ['unknown', 'passed']);
  manifest.paragraphs.splice(1, 1);
  assert.deepEqual(check(70), ['unknown', 'passed']);
});

test('a complete unique table can be located despite wrapped cells and repeated numbers', () => {
  const cell = (text) => '<w:tc><w:p><w:r><w:t>' + text + '</w:t></w:r></w:p></w:tc>';
  const table = '<w:tbl><w:tr>' + cell('Test conditions') + cell('4') + '</w:tr><w:tr>' + cell('Mode A') + cell('4') + '</w:tr></w:tbl>';
  const body = xml.xml2js('<w:body>' + table + '</w:body>').elements[0];
  const manifest = { pdf: { pages: 2 }, paragraphs: [], blocks: { items: [] } };
  const lines = ['Test', 'conditions', '4', 'Mode A', '4'].map((text) => ({ text, page: 1 }));
  attachPdfLayout(manifest, { body }, { lines });
  assert.equal(manifest.tables[0].evidence, 'pdf-complete-table');
  assert.equal(manifest.tables[0].startPage, 1);
  for (const ambiguous of [[...lines, ...lines], lines.slice(1), [...lines.slice(0, -1), { text: '4', page: 2 }]]) {
    attachPdfLayout(manifest, { body }, { lines: ambiguous });
    assert.equal(manifest.tables[0].startPage, undefined);
  }
});

test('resampled raster matching requires a unique source and a unique occurrence', {
  skip: !process.env.VERSE_TEST_PDF,
}, async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'verse-scaled-'));
  t.after(() => rm(dir, { recursive: true, force: true, maxRetries: 3 }));
  execFileSync(process.env.VERSE_PYTHON ?? (process.platform === 'win32' ? 'python' : 'python3'),
    ['-X', 'utf8', '-B', '-c', `
import fitz, sys, zipfile
from pathlib import Path
root = Path(sys.argv[1])
def image(width, delta=0):
    colors = bytes(c for i in range(width) for c in (15 + 200 * i // width + delta, 110, 60))
    return fitz.Pixmap(fitz.csRGB, width, width//2, colors * (width//2), False).tobytes('png')
for name in ['one', 'similar']:
    with zipfile.ZipFile(root / (name+'.docx'), 'w') as doc:
        doc.writestr('word/media/figure.png', image(512))
        if name == 'similar':
            doc.writestr('word/media/near.png', image(512, 1))
for count in [1, 2]:
    with fitz.open() as pdf:
        page = pdf.new_page()
        for i in range(count):
            page.insert_image(fitz.Rect(10, 10+i*160, 266, 138+i*160), stream=image(256))
        pdf.save(root / (str(count)+'.pdf'))
`, dir], { windowsHide: true });
  const extract = async (file, count) => (await pdfEvidence(join(dir, count + '.pdf'), 20000, join(dir, file + '.docx'))).images;
  assert.equal((await extract('one', 1))[0].scaledPart, 'word/media/figure.png');
  assert.equal((await extract('similar', 1))[0].scaledPart, undefined);
  assert.ok((await extract('one', 2)).every((i) => !i.scaledPart));
});

async function fixture(t, tall = false) {
  const dir = await mkdtemp(join(tmpdir(), 'verse-pdf-layout-'));
  t.after(() => rm(dir, { recursive: true, force: true, maxRetries: 3 }));
  const docx = join(dir, 'source.docx');
  execFileSync(process.env.VERSE_PYTHON ?? (process.platform === 'win32' ? 'python' : 'python3'),
    ['-X', 'utf8', '-B', '-c', `
import fitz, io, os, sys
from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
docx, rows = sys.argv[1], int(sys.argv[2])
doc = Document()
image = fitz.Pixmap(fitz.csRGB, 110, 60, bytes([12, 122, 180]) * 6600, False).tobytes('png')
shape = doc.add_picture(io.BytesIO(image), width=Pt(110))
shape._inline.docPr.set('descr', 'Experimental pressure profile')
doc.add_paragraph('Figure 1 Pressure profile', style='Caption')
doc.add_paragraph('Table 1 Measurements', style='Caption')
table = doc.add_table(rows=rows+1, cols=1)
table.cell(0,0).text = 'Sample points'
table.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
for i in range(1, rows + 1):
    table.cell(i,0).text = f'Record {i}'
doc.add_section()
doc.add_paragraph('Section two')
doc.save(docx)
if rows == 2:
    for mode in ['good', 'above', 'duplicate', 'missing']:
        with fitz.open() as pdf:
            page = pdf.new_page()
            page.insert_image(fitz.Rect(80, 80, 190, 140), stream=image)
            if mode == 'duplicate':
                page.insert_image(fitz.Rect(250, 80, 360, 140), stream=image)
            page.insert_text((80, 65 if mode == 'above' else 175), 'Figure 1 Pressure profile')
            page.insert_text((80, 220), 'Table 1 Measurements')
            page.insert_text((80, 250), 'Sample points')
            page.insert_text((80, 280), 'Record 1')
            page = pdf.new_page()
            if mode != 'missing':
                page.insert_text((80, 70), 'Sample points')
                page.insert_text((80, 100), 'Record 2')
            page = pdf.new_page()
            page.insert_text((80, 70), 'Section two')
            pdf.save(os.path.join(os.path.dirname(docx), mode + '.pdf'))
`, docx, tall ? '75' : '2'], { windowsHide: true });
  const sourceSha256 = await fingerprint(docx);
  return async (mode) => {
    const path = join(dir, mode + '.pdf');
    const engine = tall ? { engine: 'libreoffice' } : { engine: 'pdf', pdf: { path, sourceSha256, sha256: await fingerprint(path) } };
    const rules = [
      { id: 'images', kind: 'imageAnchors', args: { minImages: 1 } },
      { id: 'caption', kind: 'captions', args: { items: [{ prefix: 'Figure', requireImages: true }, { prefix: 'Table' }] } },
      { id: 'layout', kind: 'paginationLayout', args: { tables: [{ tableOrdinal: 0, spansPages: true, repeatHeaderWhenSplit: true }],
        sections: [{ sectionIndex: 0, startPage: 1 }, ...(!tall ? [{ sectionIndex: 1, startPage: 3 }] : [])] } },
      { id: 'media', kind: 'mediaAccessibility', args: { exact: true, requireAlt: true } },
    ];
    const { result } = await runLocal(docx, 'read', { op: 'verse.acceptance', args: { ...engine, rules, evidenceMode: 'full' } });
    assert.equal(await fingerprint(docx), sourceSha256);
    return result.results;
  };
}

test('PDF raster identity, caption geometry, repeated headers and section boundaries use physical coordinates', {
  skip: !process.env.VERSE_TEST_PDF, timeout: 90000,
}, async (t) => {
  const read = await fixture(t);
  const good = await read('good');
  assert.deepEqual(good.map((r) => r.status), Array(4).fill('passed'), JSON.stringify(good));
  const [table, , section] = good[2].evidence.checks;
  assert.deepEqual([table.startPage, table.endPage, section.startPage], [1, 2, 3]);
  assert.deepEqual(table.repeatedHeaders[0].lines.map((l) => l.page), [1, 2]);
  assert.equal(good[0].evidence.images[0].exact.topPt, 80);
  assert.equal((await read('above'))[0].status, 'failed');
  assert.equal((await read('duplicate'))[0].status, 'unknown');
  assert.equal((await read('missing'))[2].status, 'unknown');
});

test('LibreOffice measures an embedded image, its caption and a real multi-page table', {
  skip: !process.env.VERSE_TEST_LIBREOFFICE, timeout: 210000,
}, async (t) => {
  const read = await fixture(t, true);
  const results = await read('libreoffice');
  assert.deepEqual(results.map((r) => r.status), Array(4).fill('passed'), JSON.stringify(results));
  assert.equal(results[0].evidence.images[0].exact.captionBelow, true);
  assert.ok(results[2].evidence.checks[0].repeatedHeaders[0].lines.length >= 2);
});
