import { posix } from 'node:path';
import xml from 'xml-js';
import { attachAnchors } from './anchors-layout.mjs';
import { paragraphText } from './docx-structure.mjs';
import { attr, child, children, descendants, local } from './package-evidence.mjs';
import { compact, group, lineResolver } from './pdf-mapping.mjs';

function mediaParts(files) {
  const data = files?.['word/_rels/document.xml.rels'];
  if (!data) return new Map();
  const source = new TextDecoder().decode(data);
  if (/<!DOCTYPE/iu.test(source)) return new Map();
  const parts = new Map();
  try {
    for (const rel of descendants(xml.xml2js(source), 'Relationship')) {
      if (/^external$/iu.test(attr(rel, 'TargetMode')) || !attr(rel, 'Type')?.endsWith('/image')) continue;
      if (!attr(rel, 'Id') || !attr(rel, 'Target')) continue;
      const id = attr(rel, 'Id'), target = decodeURIComponent(attr(rel, 'Target'));
      const part = target.startsWith('/') ? posix.normalize(target).slice(1) : posix.join('word', target);
      parts.set(id, parts.has(id) ? null : part);
    }
  } catch { return new Map(); }
  return parts;
}

function imagesOf(paragraphs, files, evidence) {
  const assets = mediaParts(files);
  const images = [];
  for (const [i, p] of paragraphs.entries()) {
    for (const drawing of [...descendants(p, 'drawing'), ...descendants(p, 'pict')]) {
      const shape = child(drawing, 'inline') ?? child(drawing, 'anchor');
      const refs = shape ? descendants(shape, 'blip') : descendants(drawing, 'imagedata');
      if (!refs.length) continue;
      for (const ref of refs) {
        const relationshipId = attr(ref, shape ? 'embed' : 'id');
        const part = assets.get(relationshipId);
        const kind = shape && (child(drawing, 'inline') ? 'inline' : 'floating');
        images.push({ index: images.length + 1, kind, relationshipId, paragraphIndex: i + 1,
          anchorNodeId: attr(p, 'paraId'), part, raster: part && evidence.media?.[part] });
      }
    }
  }
  // A digest identifies pixels, not an occurrence. Repeated assets must not
  // acquire page evidence by merely zipping two lists in presentation order.
  const key = (r) => r?.digest && [r.width, r.height, r.digest].join(':');
  const pdf = group(evidence.images ?? [], key);
  const doc = group(images, (i) => key(i.raster));
  const scaled = group(evidence.images ?? [], (i) => i.scaledPart);
  for (const image of images) {
    const k = key(image.raster);
    delete image.raster;
    const candidates = pdf.get(k) ?? scaled.get(image.part);
    delete image.part;
    if (doc.get(k)?.length !== 1 || candidates?.length !== 1) continue;
    const [{ page, leftPt, topPt, widthPt, heightPt, meanSquaredError }] = candidates;
    Object.assign(image, { page, leftPt, topPt, widthPt, heightPt, meanSquaredError,
      evidence: meanSquaredError === undefined ? 'pdf-unique-raster' : 'pdf-scaled-raster' });
  }
  return images;
}

function tableSpan(table, tableOrdinal, ctx) {
  const { indices, locations, hits, occurrences } = ctx;
  const rows = children(table, 'tr');
  const cells = rows.map((row) => descendants(row, 'p').filter((p) => paragraphText(p) || descendants(p, 'drawing').length));
  const ids = descendants(table, 'p').map((p) => indices.get(p));
  const result = { tableOrdinal, nestingLevel: 1, start: ids[0], end: ids.at(-1) };
  if (!rows.length || descendants(table, 'tbl').length) return result;
  // Short numeric cells often repeat. A unique complete run of cell text
  // on one page can still locate the entire table without matching by order.
  const key = ctx.tableKeys.get(table);
  if (key && ctx.byTableText.get(key)?.length === 1) {
    const sequence = ctx.resolve(key);
    if (sequence?.length && sequence[0].page === sequence.at(-1).page)
      return { ...result, startPage: sequence[0].page, endPage: sequence[0].page, evidence: 'pdf-complete-table' };
  }
  const headers = rows.map((row) => {
    const prop = child(child(row, 'trPr'), 'tblHeader');
    return !!prop && !['0', 'off', 'false'].includes(String(attr(prop, 'val')).toLowerCase());
  });
  const firstBody = headers.indexOf(false);
  // A header paragraph can have one PDF line per page. Require a single
  // source occurrence and a consistent column before using these positions.
  const headerMarkers = new Map();
  for (const p of cells.slice(0, Math.max(0, firstBody)).flat()) {
    const key = compact(paragraphText(p)), lines = hits.get(key);
    if (occurrences.get(key)?.length !== 1 || !lines?.length ||
        new Set(lines.map((l) => l.page)).size !== lines.length ||
        lines.some((l) => !Number.isFinite(l.leftPt) || !Number.isFinite(l.topPt) || Math.abs(l.leftPt - lines[0].leftPt) > 1)) continue;
    headerMarkers.set(p, { lines, paragraphIndex: indices.get(p) });
  }
  const rowPages = cells.map((ps) => ps.map((p) => locations.get(indices.get(p)) ?? headerMarkers.get(p)?.lines[0]).filter(Boolean));
  const begin = rowPages[0], last = rowPages.at(-1);
  if (!begin.length || !last.length || begin.length !== cells[0].length || last.length !== cells.at(-1).length) return result;
  const startPage = Math.min(...begin.map((l) => l.page));
  const endPage = Math.max(...last.map((l) => l.endPage ?? l.page));
  const body = rowPages.slice(Math.max(0, firstBody)).flat();
  if (startPage > endPage || rowPages.flat().some((l) => l.page < startPage || (l.endPage ?? l.page) > endPage)) return result;
  Object.assign(result, { startPage, endPage, evidence: 'pdf-table-boundaries' });
  if (endPage > startPage && firstBody > 0 && !headers.slice(firstBody).some(Boolean)) {
    // Keep the physical evidence independent of the XML repeat flag.
    const proven = [...headerMarkers.values()].filter(({ lines }) => lines.length === endPage - startPage + 1 &&
      lines.every((line, i) => line.page === startPage + i &&
        body.some((b) => b.page === line.page) &&
        body.every((b) => b.page !== line.page || b.topPt > line.topPt)));
    if (cells.slice(0, firstBody).every((ps) => ps.length && ps.every((p) =>
      proven.some((m) => m.paragraphIndex === indices.get(p))))) result.repeatedHeaders = proven;
  }
  return result;
}

function sectionSpans(body, tables, ctx) {
  const sections = [];
  let content = [];
  for (const block of children(body)) {
    const section = local(block.name) === 'sectPr' ? block : child(child(block, 'pPr'), 'sectPr');
    if (block !== section && (tables.has(block) || paragraphText(block) || descendants(block, 'drawing').length ||
        descendants(block, 'br').some((br) => attr(br, 'type') === 'page'))) content.push(block);
    if (!section) continue;
    sections.push({ content, startKind: attr(child(section, 'type'), 'val') ?? 'nextPage' });
    content = [];
  }
  if (content.length || !sections.length) sections.push({ content });
  const boundary = (block, end) => {
    if (tables.has(block)) return tables.get(block)[end ? 'endPage' : 'startPage'];
    const ps = local(block?.name) === 'p' ? [block] : descendants(block, 'p');
    const line = ctx.locations.get(ctx.indices.get(end ? ps.at(-1) : ps[0]));
    return end ? line?.endPage ?? line?.page : line?.page;
  };
  return sections.map(({ content, startKind }, i) => ({
    index: i + 1, startKind,
    startPage: i === 0 ? 1 : boundary(content[0], false),
    endPage: i === sections.length - 1 ? ctx.totalPages : boundary(content.at(-1), true),
    evidence: 'pdf-section-boundaries',
  }));
}

export function attachPdfLayout(manifest, { body, files }, evidence) {
  const paragraphs = descendants(body, 'p');
  const indices = new Map(paragraphs.map((p, i) => [p, i + 1]));
  const locations = new Map(manifest.paragraphs.map((row) => [row.paragraphIndex, row]));
  const mapped = manifest.blocks.items.filter((item) => item.paragraphIndex && item.nodeId);
  manifest.images = imagesOf(paragraphs, files, evidence);
  manifest.captions = attachAnchors(manifest, mapped);
  for (const image of manifest.images) {
    if (image.kind === 'floating') {
      image.anchorPage = locations.get(image.paragraphIndex)?.page;
      const caption = manifest.captions.find((c) => c.nodeId === image.captionNodeId);
      if (image.samePage && Number.isFinite(caption?.topPt))
        image.captionBelow = caption.topPt >= image.topPt + image.heightPt - 1;
    } else if (image.kind === 'inline' && image.page && !locations.has(image.paragraphIndex))
      locations.set(image.paragraphIndex, image);
  }
  const ctx = { indices, locations, totalPages: manifest.pdf.pages,
    occurrences: group(paragraphs, (p) => compact(paragraphText(p))),
    hits: group(evidence.lines, (l) => compact(l.text)) };
  const xmlTables = descendants(body, 'tbl');
  ctx.tableKeys = new Map();
  for (const table of xmlTables) {
    const cells = descendants(table, 'tc');
    if (cells.length < 2 || descendants(table, 'drawing').length || descendants(table, 'pict').length ||
        descendants(table, 'tbl').length || !cells.every((c) => compact(paragraphText(c)))) continue;
    ctx.tableKeys.set(table, cells.map((c) => compact(paragraphText(c))).join(''));
  }
  ctx.byTableText = group(xmlTables, (t) => ctx.tableKeys.get(t));
  ctx.resolve = lineResolver(evidence);
  manifest.tables = xmlTables.map((table, i) => tableSpan(table, i, ctx));
  const tables = new Map(xmlTables.map((table, i) => [table, manifest.tables[i]]));
  manifest.sections = sectionSpans(body, tables, ctx);
}
