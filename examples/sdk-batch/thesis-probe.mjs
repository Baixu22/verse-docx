import { createHash } from 'node:crypto';
import { createReadStream } from 'node:fs';
import { open, readdir } from 'node:fs/promises';
import { basename, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { SuperDocClient } from '@superdoc/sdk';

const fixtures = fileURLToPath(new URL('../../apps/docs/public/fixtures/word-compatibility/', import.meta.url));

async function digest(path) {
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(path)) hash.update(chunk);
  return hash.digest('hex');
}

async function* pages(fetchPage) {
  let offset = 0;
  let expectedTotal;
  for (;;) {
    const result = await fetchPage({ offset, limit: 100 });
    const { items, total, page } = result;
    expectedTotal ??= total;
    if (!Number.isInteger(total) || total !== expectedTotal || page.offset !== offset || page.returned !== items.length) {
      throw new Error('Incomplete SDK result page');
    }
    offset += items.length;
    if (offset > total || (!items.length && offset < total)) throw new Error('Inconsistent SDK result count');
    yield result;
    if (offset === total) return;
  }
}

async function listAll(domain) {
  const result = [];
  for await (const page of pages((input) => domain.list(input))) result.push(...page.items);
  return result;
}

async function readRunStyles(doc) {
  const select = { type: 'text', mode: 'regex', pattern: '.+' };
  const runs = [];
  const queryPages = [];
  let matches = 0;
  let blocksWithoutRuns = 0;
  for await (const { items, meta, page } of pages((input) => doc.query.match({ select, ...input }))) {
    queryPages.push({
      offset: page.offset,
      returned: page.returned,
      effectiveResolved: meta?.effectiveResolved ?? null,
      diagnostics: meta?.diagnostics?.map((detail) => detail.code) ?? [],
    });
    matches += items.length;
    for (const item of items) {
      for (const block of item.blocks) {
        if (!block.runs.length) blocksWithoutRuns++;
        for (const run of block.runs) {
          const { effective, fontSizePt } = run.styles;
          runs.push({
            block: block.blockId,
            range: run.range,
            queryOffset: page.offset,
            paragraphStyle: block.paragraphStyle?.styleId,
            directSizePt: fontSizePt,
            effectiveSizePt: effective?.fontSizePt,
            latinFont: effective?.fontFamily,
            bold: effective?.bold,
            italic: effective?.italic,
          });
        }
      }
    }
  }
  return { matches, blocksWithoutRuns, queryPages, runs };
}

async function readFields(doc) {
  const items = [];
  // Keep the story projection separate. Its IDs differ from the discovery items.
  const cachedPageRefs = new Map();
  let storiesAvailable = false;
  for await (const result of pages((input) => doc.fields.list(input))) {
    items.push(...result.items);
    for (const story of result.stories ?? []) {
      storiesAvailable = true;
      for (const field of story.fields) {
        if (!/^\s*PAGEREF\b/i.test(field.instructionText)) continue;
        const key = JSON.stringify([story.storyId, field.fieldNodeId]);
        cachedPageRefs.set(key, {
          story: story.storyId,
          block: field.paraId,
          field: field.fieldNodeId,
          instruction: field.instructionText,
          result: field.resultText ?? null,
          complete: field.complete,
        });
      }
    }
  }
  return { items, cachedPageRefs: storiesAvailable ? [...cachedPageRefs.values()] : null };
}

function referenceFacts(fields, bookmarks) {
  const names = new Set(bookmarks.map((item) => item.name));
  return fields
    .filter((item) => ['REF', 'PAGEREF', 'NOTEREF'].includes(item.fieldType))
    .map((item) => {
      const match = /^\s*(?:REF|PAGEREF|NOTEREF)\s+(?:"([^"]+)"|([^\s\\"]+))(?=\s|$)/i.exec(item.instruction);
      const target = match?.[1] ?? match?.[2] ?? null;
      return {
        story: item.address.storyId,
        block: item.address.blockId,
        field: item.id,
        type: item.fieldType,
        target,
        bookmarkListed: target === null ? null : names.has(target),
        resultPresent: Boolean(item.resolvedText?.trim()),
        pageResult: item.fieldType === 'PAGEREF' ? item.resolvedText ?? null : undefined,
      };
    });
}

async function inspect(doc) {
  const { counts } = await doc.info();
  const model = await doc.get({ options: { includeResolved: true, includeProvenance: true } });
  const sections = await listAll(doc.sections);
  const { items: fields, cachedPageRefs } = await readFields(doc);
  const bookmarks = await listAll(doc.bookmarks);
  const refs = await listAll(doc.crossRefs);
  const captions = await listAll(doc.captions);
  const citations = await listAll(doc.citations);
  const sources = await listAll(doc.citations.sources);
  const toc = await listAll(doc.toc);
  const topLevelTables = [];
  const styles = new Map();
  for (const block of model.body) {
    const paragraph = block.paragraph ?? block.heading;
    const id = paragraph?.styleRef;
    if (id && !styles.has(id)) {
      const style = model.styles?.paragraph?.[id];
      styles.set(id, {
        id,
        basedOn: style?.basedOn,
        exampleParaId: block.paragraphIds?.paraId,
        exampleResolvedIndent: paragraph.resolved?.indent,
        fonts: style?.resolvedRun?.fonts,
        fontSizePt: style?.resolvedRun?.fontSize,
        sizeSource: style?.runProvenance?.fontSize?.source,
        sizeStyle: style?.runProvenance?.fontSize?.sourceRef,
      });
    }
    if (block.kind !== 'table') continue;
    const { rows, columns } = block.table;
    const props = block.id ? await doc.tables.getProperties({ nodeId: block.id }) : null;
    topLevelTables.push({
      id: block.id,
      rows: rows.length,
      gridColumns: columns?.length ?? null,
      mergedCells: rows.flatMap((row) => row.cells).filter((c) => c.colSpan > 1 || c.rowSpan > 1).length,
      firstRowHeaderCells: rows[0]?.cells.filter((c) => c.header).length ?? 0,
      firstRowRepeatFlag: rows[0]?.props?.repeatHeader ?? null,
      directBorders: props?.borders ?? null,
    });
  }
  return {
    counts,
    diagnostics: model.diagnostics?.map((item) => item.code) ?? [],
    textMatches: await readRunStyles(doc),
    topLevelParagraphStyles: [...styles.values()],
    sections: sections.map(({ index, pageSetup, margins, pageNumbering, headerFooterMargins }) => ({
      index,
      pageSetup,
      margins,
      pageNumbering,
      headerFooterMargins,
    })),
    topLevelTables,
    fieldTypes: Object.fromEntries(
      Object.entries(Object.groupBy(fields, (f) => f.fieldType)).map(([type, items]) => [type, items.length]),
    ),
    bookmarkCount: bookmarks.length,
    crossRefsListed: refs.length,
    referenceFields: referenceFacts(fields, bookmarks),
    cachedPageRefs,
    captions: captions.map(({ id, label, number }) => ({ id, label, number })),
    citationsListed: citations.length,
    citationSourcesListed: sources.length,
    toc: toc.map(({ id, entryCount, sourceConfig }) => ({ id, entryCount, sourceConfig })),
  };
}

async function probe(client, path) {
  const sha256 = await digest(path);
  const doc = await client.open({ doc: path });
  let facts;
  try {
    facts = await inspect(doc);
  } finally {
    await doc.close();
  }
  if (sha256 !== await digest(path)) throw new Error('Input changed during inspection');
  return { file: basename(path), sha256, ...facts };
}

const [output, ...inputs] = process.argv.slice(2);
if (!output || !/\.jsonl$/i.test(output) || !inputs.length || (inputs.includes('--corpus') && inputs.length !== 1)) {
  throw new Error('Usage: node thesis-probe.mjs <new.jsonl> <file.docx ... | --corpus>');
}
const files = inputs[0] === '--corpus'
  ? (await readdir(fixtures)).filter((name) => name.endsWith('.docx')).sort().map((name) => resolve(fixtures, name))
  : inputs.map((input) => resolve(input));
if (!files.length || !files.every((path) => /\.docx$/i.test(path))) throw new Error('Expected DOCX inputs');
const report = await open(output, 'wx');
try {
  for (let start = 0; start < files.length; start += 10) {
    const client = new SuperDocClient();
    try {
      await client.connect();
      for (const file of files.slice(start, start + 10)) {
        let record;
        try {
          record = await probe(client, file);
        } catch (error) {
          record = { file: basename(file), error: error.message };
          process.exitCode = 1;
        }
        await report.writeFile(JSON.stringify(record) + '\n');
      }
    } finally {
      await client.dispose();
    }
  }
} finally {
  await report.close();
}
