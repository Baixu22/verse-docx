import { splitDocument } from './section-edits.mjs';
import { checkFooterPages } from './pdf-renderer.mjs';
import { tableAddresses, checkTableFormat, xmlTables } from './table-format.mjs';
import { checkTypography, checkRunning, checkEquations } from './typesetting.mjs';
import { checkAbstract, compileProfile, profileResult } from './profile.mjs';
import { checkBlindReview } from './blind-review.mjs';
import { projectRule } from './report.mjs';
import { checkPaginationLayout } from './pagination-layout.mjs';
import { createHash } from 'node:crypto';
import { extractStyleProfile, profileToRules } from './style-profile.mjs';
import { readPackage, storyText, child as xmlChild, children as xmlChildren, descendants as xmlDescendants, attr as xmlAttr } from './package-evidence.mjs';
import { checkCaptions, checkCitations, checkNumbering } from './numbering.mjs';
import { compileThesisPlan } from './thesis-plan.mjs';
import { fieldTarget } from './field-structure.mjs';
import { checkImages } from './image-checks.mjs';
import { parseCaptionText } from './renderer.mjs';
import { checkReferences, checkToc, referenceRows, renderedToc } from './target-checks.mjs';
import { isDeepStrictEqual } from 'node:util';
import { selectionRuns } from './selection.mjs';
import { collect, collectBlocks, pages, paragraphNodes } from './inventory.mjs';
import { editImpact, listRows } from './impact.mjs';
import { fail, page } from './contracts.mjs';
import {
  acceptanceResult, checkDates, checkOutline, checkParagraphFormat, checkSections, checkText, matchesProperties,
} from './acceptance-evidence.mjs';


function search(doc, { text, regex, blockId, in: story }, window) {
  return doc.query.match({
    select: { type: 'text', mode: regex ? 'regex' : 'contains', pattern: text, caseSensitive: true },
    ...(blockId && { within: { kind: 'block', nodeType: 'paragraph', nodeId: blockId } }),
    ...(story && { in: story }),
    ...window,
  });
}

function location(item, story) {
  if (item.blocks?.length !== 1) return;
  const [{ text, blockId, range }] = item.blocks;
  if (!text || !blockId || range?.start == null) return;
  return { text, blockId, start: range.start, ...(story && { in: story }) };
}

export async function resolveAnchor(doc, anchor) {
  let found;
  for await (const batch of pages((w) => search(doc, anchor, w))) {
    for (const item of batch.items) {
      const point = location(item, anchor.in);
      if (
        !point ||
        point.text !== anchor.text ||
        (anchor.blockId && anchor.blockId !== point.blockId) ||
        (anchor.start !== undefined && anchor.start !== point.start)
      )
        continue;
      if (found) fail('AMBIGUOUS_TARGET', 'Select one of the blockId and start pairs from verse.find.');
      found = { point, target: item.target };
    }
  }
  if (!found?.target) fail('TARGET_MISSING', 'Run verse.find again with the current text and story.');
  return found;
}

// Match the whole block using the same story and UTF-16 coordinate system as resolveAnchor.
// Search snippets are clipped and may omit the very edit that moved a repeated word.
export async function anchorContext(doc, { blockId, in: story }) {
  const query = { blockId, in: story, text: '[\\s\\S]+', regex: true };
  let text;
  for await (const batch of pages((w) => search(doc, query, w))) {
    const blocks = batch.items[0]?.blocks;
    const block = blocks?.[0];
    if (batch.total !== 1 || blocks?.length !== 1 || block?.blockId !== blockId ||
        block.range?.start !== 0 || block.range.end !== block.text?.length)
      fail('ANCHOR_CONTEXT_UNAVAILABLE', 'Cannot verify a unique complete block for this selection.');
    text = block.text;
  }
  return text;
}

async function find(doc, input) {
  const result = await search(doc, input, { offset: input.offset, limit: input.limit });
  const items = result.items.map((item) => {
    const anchor = location(item, input.in);
    const { snippet, highlightRange: range } = item;
    const context =
      input.context && snippet && range
        ? {
            left: snippet.slice(Math.max(0, range.start - input.context), range.start),
            right: snippet.slice(range.end, range.end + input.context),
          }
        : undefined;
    return {
      anchor,
      context,
      end: item.blocks[0]?.range.end,
      styleId: item.blocks[0]?.paragraphStyle?.styleId,
      target: item.target,
      runs: input.runs
        ? item.blocks.flatMap((b) =>
            b.runs.map(({ range, styles, text }) =>
              !result.meta?.effectiveResolved && !text && range.end > range.start
                ? { blockId: b.blockId, range, diagnostic: 'Read this selection with verse.format.' }
                : { blockId: b.blockId, range, styles },
            ),
          )
        : undefined,
    };
  });
  const end = input.offset + items.length;
  return {
    total: result.total,
    items,
    next: end < result.total ? end : undefined,
    effectiveResolved: result.meta?.effectiveResolved,
    diagnostics: result.meta?.diagnostics?.map((d) => d.code),
  };
}

async function format(doc, { keys, ...anchor }) {
  const { point, target } = await resolveAnchor(doc, anchor);
  const result = { anchor: point };
  for (const view of ['direct', 'effective']) {
    const { properties } = await doc.format.readSelection({ target, view, ...(keys && { keys }) });
    result[view] = properties;
  }
  return result;
}

async function profile(doc, input, individual = false) {
  const groups = new Map();
  const items = [];
  const diagnostics = new Set();
  const filter = Object.entries(input.where ?? {});
  const keys = [...new Set([...input.keys, ...Object.keys(input.where ?? {})])];
  const scan = {
    runs: 0,
    missing: 0,
    blocksWithoutRuns: 0,
    queryUnresolvedPages: 0,
    recoveredSelections: 0,
    splitSelections: 0,
    unresolvedPages: 0,
    gaps: [],
  };
  const gap = (issue) => {
    if (scan.gaps.length < 5) scan.gaps.push(issue);
  };
  let total = 0;
  const query = { text: '.+', regex: true, in: input.in, blockId: input.blockId };
  for await (const batch of pages((w) => search(doc, query, w))) {
    const incomplete = !batch.meta?.effectiveResolved;
    if (incomplete) scan.queryUnresolvedPages++;
    let placeholders = 0,
      unresolved = 0;
    for (const issue of batch.meta?.diagnostics ?? []) diagnostics.add(issue.code);
    for (const item of batch.items) {
      for (const block of item.blocks) {
        const { blockId } = block;
        const placeholder =
          incomplete && block.runs.length === 1 && !block.runs[0].text && block.range.end > block.range.start;
        if (placeholder) placeholders++;
        const styleId = block.paragraphStyle?.styleId ?? null;
        if (input.styleId && input.styleId !== styleId) continue;
        if (!block.runs.length) {
          scan.blocksWithoutRuns++;
          gap({ blockId, reason: 'no-runs' });
        }
        const parts = placeholder
          ? await selectionRuns(doc, item.target, block, keys)
          : block.runs.map((run) => ({ range: run.range, values: run.styles?.effective ?? {} }));
        const previous = scan.missing;
        for (const { range, values: effective, reason } of parts) {
          scan.runs++;
          const values = Object.fromEntries(
            keys.map((k) => [k, Object.hasOwn(effective, k) ? (effective[k] ?? null) : null]),
          );
          const absent = keys.filter((k) => values[k] === null);
          if (absent.length) {
            scan.missing++;
            gap({ blockId, range, reason, keys: absent });
          }
          if (individual) {
            if (!filter.every(([k, v]) => isDeepStrictEqual(v, values[k]))) continue;
            if (total++ < input.offset || items.length >= input.limit) continue;
            const row = { blockId, range, styleId, values, source: placeholder ? 'selection' : 'query' };
            if (input.anchors && block.text.length === block.range.end - block.range.start) {
              const text = block.text.slice(range.start - block.range.start, range.end - block.range.start);
              if (text) row.anchor = { text, blockId, start: range.start, in: input.in };
            }
            items.push(row);
          } else {
            const key = JSON.stringify([styleId, values]);
            if (!groups.has(key)) groups.set(key, { styleId, values, count: 0, example: { blockId, range } });
            const group = groups.get(key);
            group.count++;
            if (placeholder) group.selectionCount = (group.selectionCount ?? 0) + 1;
          }
        }
        if (placeholder) {
          if (scan.missing > previous) unresolved++;
          else {
            scan.recoveredSelections++;
            if (parts.length > 1) scan.splitSelections++;
          }
        }
      }
    }
    if (
      incomplete &&
      (!placeholders ||
        unresolved ||
        !batch.meta?.diagnostics?.length ||
        batch.meta.diagnostics.some((d) => d.code !== 'run-projection-unavailable'))
    ) {
      scan.unresolvedPages++;
      gap({ offset: batch.page.offset, reason: 'unresolved-query', blockId: batch.items[0]?.blocks[0]?.blockId });
    }
  }
  const next = input.offset + items.length;
  const result = individual
    ? { total, items, next: next < total ? next : undefined }
    : page(
        [...groups.values()].sort((a, b) => b.count - a.count),
        input,
      );
  return { ...scan, diagnostics: [...diagnostics], ...result };
}

// Capture style evidence without the query's session-specific handles or any paragraph text.
export async function inlineEvidence(doc) {
  const byBlock = new Map();
  let incomplete = false;
  for await (const batch of pages((w) => search(doc, { text: '.+', regex: true }, w))) {
    if (!batch.meta?.effectiveResolved) incomplete = true;
    for (const { blocks } of batch.items) {
      for (const { blockId, runs } of blocks) {
        if (!runs.length) incomplete = true;
        if (!byBlock.has(blockId)) byBlock.set(blockId, []);
        const evidence = byBlock.get(blockId);
        for (const { range, styles } of runs) evidence.push([range, styles]);
      }
    }
  }
  return { byBlock, incomplete };
}

function cellText(cell) {
  const lines = [];
  for (const block of cell.content) {
    const inlines = (block.paragraph ?? block.heading)?.inlines;
    if (!inlines || inlines.some((span) => span.kind !== 'run' || typeof span.run.text !== 'string')) return;
    lines.push(inlines.map((span) => span.run.text).join(''));
  }
  return lines.join('\n');
}

async function table(doc, input) {
  const { nodeId, row, column } = input;
  const { node } = await doc.getNodeById({ id: nodeId });
  if (!node.table) fail('NOT_TABLE', nodeId);
  const { cells } = await doc.tables.getCells({ nodeId });
  // A cell can start with a nested table. Its first addressable paragraph
  // can follow several paragraphs projected from the nested cells.
  const contents = new Map();
  for (const r of node.table.rows) {
    for (const cell of r.cells) {
      for (const block of cell.content) {
        const para = block.paragraphIds?.paraId;
        if (!para) continue;
        if (contents.has(para)) fail('AMBIGUOUS_TARGET', 'Duplicate paragraph ID in table: ' + para);
        contents.set(para, cell);
      }
    }
  }
  const selected = cells.filter(
    (c) => (row === undefined || row === c.rowIndex) && (column === undefined || column === c.columnIndex),
  );
  const subset = page(selected, input);
  return {
    nodeId,
    rows: node.table.rows.length,
    columns: node.table.columns?.length,
    ...subset,
    items: subset.items.map((c) => {
      const cell = contents.get(c.firstParagraphNodeId);
      const text = cell && cellText(cell);
      return {
        row: c.rowIndex,
        column: c.columnIndex,
        rowspan: c.rowspan,
        colspan: c.colspan,
        nodeId: c.nodeId,
        blockId: c.firstParagraphNodeId,
        blockIds: cell?.content.length > 1 ? cell.content.map((b) => b.paragraphIds?.paraId) : undefined,
        header: cell?.header,
        text,
        ...(text === undefined && { diagnostic: 'Inspect the rich cell via getNodeById.' }),
      };
    }),
  };
}

function normalizeCellText(value) {
  return String(value ?? '').replace(/[\s　]+/gu, '').trim();
}

function escapeRegex(value) {
  return String(value ?? '').replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
}

async function extractedBlocks(doc) {
  const result = await doc.extract();
  if (!Array.isArray(result?.blocks) || result.truncated || result.hasMore || result.next != null ||
      result.blocks.some((block) => block.textTruncated || typeof block.text !== 'string'))
    fail('INCOMPLETE_EXTRACT', 'Expected the complete SDK block projection.');
  return result.blocks;
}

async function content(doc, input) {
  const blocks = await extractedBlocks(doc);
  let matcher;
  if (input.text) {
    if (input.regex) {
      try {
        matcher = new RegExp(input.text, 'u');
      } catch (error) {
        fail('INVALID_PATTERN', error.message);
      }
    } else matcher = (text) => text.includes(input.text);
  }
  const filtered = blocks.filter((block) => {
    if (input.type !== 'all' && block.type !== input.type) return false;
    if (input.tableOrdinal !== undefined && block.tableContext?.tableOrdinal !== input.tableOrdinal) return false;
    if (input.nonEmpty && !String(block.text ?? '').trim()) return false;
    if (!matcher) return true;
    return typeof matcher === 'function' ? matcher(String(block.text ?? '')) : matcher.test(String(block.text ?? ''));
  });
  const items = filtered.map((block, sourceIndex) => ({
    sourceIndex: blocks.indexOf(block),
    nodeId: block.nodeId,
    type: block.type,
    text: block.text ?? '',
    ...(block.headingLevel !== undefined && { headingLevel: block.headingLevel }),
    ...(block.tableContext && { tableContext: block.tableContext }),
  }));
  return {
    total: items.length,
    items: items.slice(input.offset, input.offset + input.limit),
    next: input.offset + input.limit < items.length ? input.offset + input.limit : undefined,
    source: 'sdk.extract',
  };
}

async function tables(doc, input) {
  const blocks = input.blocks ?? await extractedBlocks(doc);
  const grouped = new Map();
  for (const block of blocks) {
    const context = block.tableContext;
    if (!context || context.tableOrdinal === undefined) continue;
    if (input.tableOrdinal !== undefined && context.tableOrdinal !== input.tableOrdinal) continue;
    const table = grouped.get(context.tableOrdinal) ?? {
      tableOrdinal: context.tableOrdinal,
      parent:
        context.parentTableOrdinal === undefined
          ? undefined
          : {
              tableOrdinal: context.parentTableOrdinal,
              row: context.parentRowIndex,
              column: context.parentColumnIndex,
            },
      cells: new Map(),
    };
    const key = `${context.rowIndex}:${context.columnIndex}`;
    const cell = table.cells.get(key) ?? {
      row: context.rowIndex,
      column: context.columnIndex,
      rowspan: context.rowspan ?? 1,
      colspan: context.colspan ?? 1,
      blockIds: [],
      texts: [],
    };
    if (!cell.blockIds.includes(block.nodeId)) cell.blockIds.push(block.nodeId);
    if (typeof block.text === 'string') cell.texts.push(block.text);
    table.cells.set(key, cell);
    grouped.set(context.tableOrdinal, table);
  }
  const addresses = input.blocks ? new Map() : await tableAddresses(doc, blocks);
  const items = [...grouped.values()].sort((a, b) => a.tableOrdinal - b.tableOrdinal).map((table) => {
    const address = addresses.get(table.tableOrdinal);
    const cells = [...table.cells.values()].map((cell) => {
      const text = cell.texts.join('\n');
      return {
        row: cell.row,
        column: cell.column,
        rowspan: cell.rowspan,
        colspan: cell.colspan,
        cellNodeId: address?.cells.find((c) => c.rowIndex === cell.row && c.columnIndex === cell.column)?.nodeId ?? null,
        blockIds: cell.blockIds,
        text: text.slice(0, input.maxCellText),
        ...(text.length > input.maxCellText && { textTruncated: true, textLength: text.length }),
        empty: !text.trim(),
      };
    });
    const rows = cells.reduce((max, cell) => Math.max(max, cell.row + cell.rowspan), 0);
    const columns = cells.reduce((max, cell) => Math.max(max, cell.column + cell.colspan), 0);
    const emptyCells = cells.filter((cell) => cell.empty).length;
    const covered = cells.reduce((sum, cell) => sum + cell.rowspan * cell.colspan, 0);
    return {
      tableOrdinal: table.tableOrdinal,
      tableNodeId: address?.nodeId ?? null,
      ...(table.parent && { parent: table.parent }),
      rows,
      columns,
      cellCount: cells.length,
      nonEmptyCells: cells.length - emptyCells,
      emptyCells,
      coverage: rows && columns ? covered / (rows * columns) : 0,
      ...(input.includeCells && { cells }),
    };
  });
  return {
    total: items.length,
    items: items.slice(input.offset, input.offset + input.limit),
    next: input.offset + input.limit < items.length ? input.offset + input.limit : undefined,
    source: 'sdk.extract.tableContext',
  };
}


function paragraphRecord(block, node, model, includeProperties) {
  const payload = node?.paragraph ?? node?.heading ?? {};
  const text = String(block.text ?? '');
  const styleId = node?.styleRef ?? payload.styleRef ?? block.paragraphStyle?.styleId ?? null;
  const row = {
    sourceIndex: block.sourceIndex,
    nodeId: block.nodeId,
    type: block.type,
    text,
    ...(block.headingLevel !== undefined && { headingLevel: block.headingLevel }),
    ...(node?.level !== undefined && { level: node.level }),
    ...(node?.kind && { kind: node.kind }),
    ...(styleId && { styleId }),
    ...(block.tableContext && { tableContext: block.tableContext }),
  };
  if (!includeProperties) return row;
  const style = styleId ? model.styles?.paragraph?.[styleId] : undefined;
  return {
    ...row,
    direct: payload.props ?? {},
    resolved: payload.resolved ?? {},
    styleProperties: style?.resolved,
    defaults: model.docDefaults?.paragraph,
  };
}

async function paragraphInventory(doc, input) {
  const [blocks, model] = await Promise.all([
    input.blocks ?? extractedBlocks(doc),
    doc.get({ options: { includeResolved: true, includeProvenance: false } }),
  ]);
  const nodes = paragraphNodes(model);
  let matcher;
  if (input.text) matcher = input.regex ? acceptanceRegex(input.text, 'u') : (value) => value.includes(input.text);
  const filtered = blocks
    .filter((block) => block.type === 'paragraph' || block.type === 'heading')
    .map((block, sourceIndex) => paragraphRecord(
      { ...block, sourceIndex }, nodes.get(block.nodeId), model, input.includeProperties,
    ))
    .filter((row) => {
      if (input.type && row.type !== input.type) return false;
      if (input.styleId && row.styleId !== input.styleId) return false;
      if (input.tableOrdinal !== undefined && row.tableContext?.tableOrdinal !== input.tableOrdinal) return false;
      if (input.nonEmpty && !String(row.text).trim()) return false;
      if (!matcher) return true;
      return typeof matcher === 'function' ? matcher(String(row.text)) : matcher.test(String(row.text));
    });
  const result = page(filtered, input);
  const items = result.items.map((row) => row.text.length > input.maxText
    ? { ...row, text: row.text.slice(0, input.maxText), textTruncated: true, textLength: row.text.length }
    : row);
  return { ...result, items, source: 'sdk.extract + sdk.get.paragraph' };
}

// These windows slice fully materialized local arrays only. Never forward Infinity to an SDK operation.
const fullWindow = { offset: 0, limit: Infinity };

async function completeItems(request) {
  const result = await request;
  if (result.total !== result.items.length || result.next != null || result.diagnostics?.length)
    fail('INCOMPLETE_PAGE', 'Expected a complete inventory before applying the condition.');
  return result.items;
}

function allParagraphs(doc, input) {
  return paragraphInventory(doc, { ...input, ...fullWindow, maxText: Infinity });
}

function fieldTypeFromInstruction(instruction, classification) {
  return String(instruction ?? '').trim().match(/^([A-Z][A-Z0-9_]*)\b/i)?.[1]?.toUpperCase() ?? String(classification ?? '').toUpperCase();
}

async function fieldInventory(doc, input) {
  const { items: bookmarks } = await collect((w) => doc.bookmarks.list(w));
  const bookmarkNames = new Set(bookmarks.map((item) => item.name));
  const rows = [];
  const seen = new Set();
  // SDK 2.26 commonly attaches the entire story mirror to the first page of items.
  // Other hosts may page both. Do not append repeated mirrors or rely on the first page alone.
  for await (const batch of pages((w) => doc.fields.list(w))) {
    for (const story of batch.stories ?? []) for (const field of story.fields ?? []) {
      const id = field.fieldNodeId ?? field.id;
      if (id == null || story.storyId == null) fail('INCOMPLETE_FIELDS', 'Missing field identity.');
      const key = JSON.stringify([story.storyId, id]);
      if (seen.has(key)) fail('INCOMPLETE_FIELDS', 'Repeated field identity within the story inventory.');
      seen.add(key);
      const instruction = field.instructionText ?? field.instruction ?? field.code ?? '';
      const target = fieldTarget(instruction);
      const fieldType = fieldTypeFromInstruction(instruction, field.classification);
      const cached = String(field.resultText ?? field.resolvedText ?? field.result ?? '').trim();
      rows.push({
        id,
        fieldNodeId: field.fieldNodeId,
        story: story.storyId,
        partUri: story.partUri,
        paragraphId: field.paraId,
        nestingDepth: field.nestingDepth,
        kind: field.kind,
        classification: field.classification,
        fieldType,
        instruction,
        target,
        cached,
        complete: field.complete !== false,
        listed: target ? bookmarkNames.has(target) : undefined,
        resolved: Boolean(cached) && (!target || bookmarkNames.has(target)),
      });
    }
    if (rows.length === batch.total) break;
    if (rows.length > batch.total || batch.page.offset + batch.page.returned === batch.total)
      fail('INCOMPLETE_FIELDS', 'Story field inventory does not match the SDK total.');
  }
  const filtered = rows.filter((row) =>
    (!input.fieldType || row.fieldType === input.fieldType.toUpperCase()) &&
    (!input.story || row.story === input.story) &&
    (!input.target || row.target === input.target) &&
    (!input.requireTarget || Boolean(row.target)),
  );
  // Text-box projections can repeat fields of the main story. Keep the original rows; a
  // matching physical candidate across stories is not proof of either one or two fields.
  const candidates = new Set(filtered.map((field) => JSON.stringify([
    field.partUri, field.id, field.paragraphId, field.nestingDepth, field.instruction,
  ])));
  const coverage = {
    projected: filtered.length, distinctCandidates: candidates.size, ambiguous: filtered.length - candidates.size,
  };
  return { ...page(filtered, input), coverage, source: 'sdk.fields.list + sdk.bookmarks.list' };
}

async function media(doc, input, context = {}) {
  const first = await doc.images.list({ offset: 0, limit: 100 });
  const native = !first.page && Array.isArray(first.items) && first.items.length === first.total && !first.hasMore && first.next == null
    ? first.items : (await collect((w) => w.offset ? doc.images.list(w) : first)).items;
  const blocks = input.blocks ?? await extractedBlocks(doc);
  const exact = input.exact ? input.render ?? await context.render(blocks, { engine: input.engine, pdf: input.pdf, timeoutMs: input.timeoutMs }) : undefined;
  const inline = native.every((img) => img.address?.placement === 'inline') &&
    exact?.images?.length === native.length && exact.images.every((img) => img.kind === 'inline');
  const items = native.map((image, index) => {
    const properties = image.properties ?? {};
    const rid = /^img:\d+:word_document\.xml:(.+)$/u.exec(image.sdImageId ?? '')?.[1];
    const candidates = exact?.images?.filter((r) => (r.relationshipId && r.relationshipId === rid) ||
      (r.anchorNodeId && image.anchorRef?.blockId === r.anchorNodeId));
    const exactImage = candidates?.length === 1 ? candidates[0]
      : inline && !['libreoffice', 'pdf'].includes(exact?.engine) ? exact.images[index] : undefined;
    const alt = String(properties.description ?? '').trim() || String(properties.alt ?? '').trim();
    const placeholderAlt = /^(?:picture|image|图片|图像)\s*\d*$/iu.test(alt);
    const blockId = image.anchorRef?.blockId;
    const at = blockId ? blocks.findIndex((b) => b.nodeId === blockId || b.nodeId?.startsWith('img:' + blockId + ':')) : -1;
    const next = at >= 0 ? blocks[at + 1] : undefined;
    const captionText = exact ? exactImage?.captionText : parseCaptionText(next?.text)?.kind === 'figure' ? next.text : undefined;
    const row = {
      imageId: image.sdImageId,
      nodeId: image.address?.nodeId,
      blockId: image.anchorRef?.blockId,
      placement: image.address?.placement ?? properties.placement,
      alt,
      description: String(properties.description ?? '').trim(),
      title: String(properties.title ?? properties.name ?? '').trim(),
      decorative: properties.decorative === true,
      hasAlt: Boolean(alt) && !placeholderAlt,
      placeholderAlt,
      hasCaption: Boolean(captionText) || (!exact && properties.hasCaption === true),
      captionText,
      wrap: properties.wrap,
      size: properties.size,
      hyperlink: properties.hyperlink,
      ...(exactImage && {
        exact: {
          index: exactImage.index,
          kind: exactImage.kind,
          evidence: exactImage.evidence,
          meanSquaredError: exactImage.meanSquaredError,
          page: exactImage.page,
          paragraphIndex: exactImage.paragraphIndex,
          anchorNodeId: exactImage.anchorNodeId,
          anchorStart: exactImage.anchorStart,
          anchorEnd: exactImage.anchorEnd,
          captionNodeId: exactImage.captionNodeId,
          captionPage: exactImage.captionPage,
          captionDistance: exactImage.captionDistance,
          samePage: exactImage.samePage,
          captionBelow: exactImage.captionBelow,
          captionMatch: exactImage.captionMatch,
          leftPt: exactImage.leftPt,
          topPt: exactImage.topPt,
          widthPt: exactImage.widthPt,
          heightPt: exactImage.heightPt,
        },
      }),
    };
    return input.includeData ? row : { imageId: row.imageId, nodeId: row.nodeId, blockId: row.blockId, hasAlt: row.hasAlt, hasCaption: row.hasCaption, ...(row.exact && { exact: row.exact }) };
  });
  return {
    total: items.length,
    items: items.slice(input.offset, input.offset + input.limit),
    next: input.offset + input.limit < items.length ? input.offset + input.limit : undefined,
    source: input.exact ? 'sdk.images.list + ' + exact.engine : 'sdk.images.list',
  };
}

function captionNumberText(blockText, label) {
  const pattern = new RegExp(`^${escapeRegex(label)}\\s+([0-9]+(?:[-.][0-9A-Za-z]+)*)`, 'iu');
  return pattern.exec(String(blockText ?? '').trim())?.[1];
}

function captionKind(label) {
  const value = String(label ?? '').toLowerCase();
  if (/^(figure|fig|图|图片|插图)$/.test(value)) return 'figure';
  if (/^(table|表)$/.test(value)) return 'table';
  if (/^(equation|eq|公式)$/.test(value)) return 'equation';
  return 'custom';
}

async function nativeCaptions(doc) {
  const items = [];
  for await (const batch of pages((w) => doc.captions.list(w))) items.push(...batch.items);
  return items;
}

async function captions(doc, input, context = {}) {
  const native = await nativeCaptions(doc);
  const blocks = await extractedBlocks(doc);
  let exact;
  if (input.exact) {
    exact = await context.render(blocks, { engine: input.engine, pdf: input.pdf, timeoutMs: input.timeoutMs });
  }
  const exactByNode = new Map((exact?.captions ?? []).map((item) => [item.nodeId, item]));
  const rows = native.map((item, index) => {
    const nodeId = item.address?.nodeId ?? item.id;
    const block = blocks.find((candidate) => candidate.nodeId === nodeId);
    const precise = exactByNode.get(nodeId);
    const label = String(item.label ?? precise?.prefix ?? '').trim();
    const numberText = String(precise?.numberText ?? item.number ?? captionNumberText(block?.text, label) ?? '').trim();
    return {
      captionId: item.id,
      nodeId,
      label,
      kind: precise?.kind ?? captionKind(label),
      number: precise?.number ?? (numberText && /^\d+$/.test(numberText) ? Number(numberText) : undefined),
      numberText,
      text: item.text ?? precise?.text ?? block?.text,
      instruction: item.instruction,
      paragraphIndex: precise?.paragraphIndex,
      page: precise?.page,
      leftPt: precise?.leftPt,
      topPt: precise?.topPt,
      imageCandidates: precise?.imageCandidates ?? [],
      source: precise ? 'sdk.captions.list + ' + exact.engine : 'sdk.captions.list',
    };
  });
  for (const item of exact?.captions ?? []) {
    if (rows.some((row) => row.nodeId === item.nodeId)) continue;
    rows.push({ ...item, label: item.prefix, source: exact.engine });
  }
  if (exact) rows.sort((a, b) => (a.paragraphIndex ?? Infinity) - (b.paragraphIndex ?? Infinity));
  const filtered = rows.filter((row) => !input.label || row.label.toLowerCase() === input.label.toLowerCase());
  return {
    total: filtered.length,
    items: filtered.slice(input.offset, input.offset + input.limit),
    next: input.offset + input.limit < filtered.length ? input.offset + input.limit : undefined,
    source: input.exact ? 'sdk.captions.list + ' + exact.engine : 'sdk.captions.list',
    ...(exact && { exact: true, pageCount: exact.pdf?.pages ?? exact.pages?.length ?? 0 }),
  };
}

async function nativeToc(doc) {
  const { items } = await collect((w) => doc.toc.list(w));
  if (!items.length) return [];
  const { items: entries } = await collect((w) => doc.toc.listEntries(w));
  return items.map((item) => ({ ...item, entries: entries.filter((entry) =>
    entry.tableIdentifier === item.id || (!entry.tableIdentifier && items.length === 1)) }));
}

async function toc(doc, input, context = {}) {
  const native = await nativeToc(doc);
  let exact;
  if (input.exact) {
    exact = await context.render(await extractedBlocks(doc), { engine: input.engine, pdf: input.pdf, includeRawParagraphs: true, includeRawRelations: true, timeoutMs: input.timeoutMs });
  }
  const exactItems = exact ? renderedToc(exact) : [];
  if (!native.length && exactItems.length) return {
    ...page(exactItems.map((item) => ({ static: !!item.static, instruction: item.instruction, entryCount: item.entries.length,
      entries: input.includeEntries ? item.entries : undefined })), input),
    source: exact.engine, exact: true, pageCount: exact.pdf.pages,
  };
  const rows = native.map((item, index) => {
    const precise = exactItems.length === native.length ? exactItems[index] : undefined;
    const entries = input.includeEntries === false ? undefined : item.entries;
    return {
      tocId: item.id,
      nodeId: item.address?.nodeId,
      instruction: item.instruction,
      entryCount: item.entryCount,
      sourceConfig: item.sourceConfig,
      displayConfig: item.displayConfig,
      entries,
      exact: precise && { entries: input.includeEntries === false ? undefined : precise.entries, page: precise.page },
    };
  });
  return {
    total: rows.length,
    items: rows.slice(input.offset, input.offset + input.limit),
    next: input.offset + input.limit < rows.length ? input.offset + input.limit : undefined,
    source: input.exact ? 'sdk.toc.list + sdk.toc.listEntries + ' + exact.engine : 'sdk.toc.list + sdk.toc.listEntries',
    ...(exact && { exact: true, pageCount: exact.pdf?.pages ?? exact.pages?.length ?? 0 }),
  };
}

async function crossReferences(doc, input, context = {}) {
  const inventory = await fieldInventory(doc, fullWindow);
  const fields = inventory.items;
  const exact = input.exact ? await context.render(await extractedBlocks(doc), {
    engine: input.engine, pdf: input.pdf, includeRawRelations: true, timeoutMs: input.timeoutMs,
  }) : undefined;
  const rows = referenceRows(fields, input.types, exact);
  return {
    total: rows.length,
    items: rows.slice(input.offset, input.offset + input.limit),
    next: input.offset + input.limit < rows.length ? input.offset + input.limit : undefined,
    fieldCoverage: inventory.coverage,
    source: input.exact ? 'sdk.fields.list + sdk.bookmarks.list + ' + exact.engine : 'sdk.fields.list + sdk.bookmarks.list',
  };
}


function acceptanceRegex(pattern, flags = 'gu') {
  try {
    return new RegExp(pattern, flags);
  } catch (error) {
    fail('INVALID_PATTERN', error.message);
  }
}


function cellRows(table) {
  const rows = new Map();
  for (const cell of table.cells ?? []) {
    const row = rows.get(cell.row) ?? [];
    row.push(cell);
    rows.set(cell.row, row);
  }
  return [...rows.entries()].sort((a, b) => a[0] - b[0]).map(([row, cells]) => ({
    row,
    cells: cells.sort((a, b) => a.column - b.column),
  }));
}

async function render(doc, input, context = {}) {
  const blocks = await extractedBlocks(doc);
  const manifest = await context.render(blocks, input);
  const pages = manifest.pages ?? [];
  return {
    ...manifest,
    pages: page(pages, input),
    pageCount: manifest.pdf?.pages ?? pages.length,
    exact: manifest.exact === true,
  };
}

// Cache promises (including failures) for this revision only. An unavailable inventory must
// not be retried as a different observation or stop rules that use independent evidence.
function once(load) {
  let pending;
  return () => pending ??= load();
}

async function acceptance(doc, input, context = {}) {
  const results = [];
  const getPackage = once(() => readPackage(context));
  const getBlocks = once(() => extractedBlocks(doc));
  const getInfo = once(() => doc.info());
  const getTables = once(async () => completeItems(tables(doc, {
    ...fullWindow, includeCells: true, maxCellText: Infinity, blocks: await getBlocks(),
  })));
  const getParagraphs = once(async () => completeItems(allParagraphs(doc, {
    includeProperties: true, blocks: await getBlocks(),
  })));
  const getFields = once(async () => {
    const inventory = await fieldInventory(doc, fullWindow);
    if (inventory.coverage.ambiguous) fail('AMBIGUOUS_FIELDS',
      'The same field candidate was projected in multiple stories.', { coverage: inventory.coverage });
    return completeItems(inventory);
  });
  const getLists = once(() => completeItems(lists(doc, fullWindow)));
  const getSections = once(() => completeItems(sections(doc, fullWindow)));
  const renderRequirements = {
    rawRelations: input.rules.some((rule) => ['crossReferences', 'toc'].includes(rule.kind)),
    rawParagraphs: input.rules.some((rule) => rule.kind === 'toc' && rule.args?.verifyPageTargets === true),
  };
  const getRender = once(async () => {
    return context.render(await getBlocks(), {
      engine: input.engine, pdf: input.pdf,
      footerEvidence: input.rules.some((r) => r.kind === 'footerPageNumbers'),
      includeRawRelations: renderRequirements.rawRelations,
      includeRawParagraphs: renderRequirements.rawParagraphs,
      timeoutMs: 180000,
    });
  });
  const sdkMedia = once(async () => completeItems(media(doc, {
    ...fullWindow, includeData: true, blocks: await getBlocks(),
  }, context)));
  const exactMedia = once(async () => completeItems(media(doc, {
    ...fullWindow, includeData: true, exact: true, render: await getRender(),
  }, context)));
  for (const rule of input.rules) {
    try {
      const args = rule.args ?? {};
      if (rule.kind === 'typography' || rule.kind === 'runningStories') {
        results.push((rule.kind === 'typography' ? checkTypography : checkRunning)(rule, await getPackage()));
      } else if (['tableBorders', 'tableShading'].includes(rule.kind)) {
        results.push(checkTableFormat(rule, await getPackage()));
      } else if (rule.kind === 'equations') {
        results.push(checkEquations(rule, await getPackage()));
      } else if (rule.kind === 'abstract') {
        results.push(checkAbstract(rule, await getBlocks()));
      } else if (rule.kind === 'blindReview') {
        results.push(checkBlindReview(rule, await getPackage()));
      } else if (rule.kind === 'paginationLayout') {
        results.push(checkPaginationLayout(rule, await getRender(), args.tables ? await getPackage() : undefined));
      } else if (rule.kind === 'requiredText') {
        const pkg = args.scope === 'document' && await getPackage();
        const projection = pkg && storyText(pkg, args.regions);
        results.push(checkText(rule, projection?.blocks ?? await getBlocks(), projection?.coverage));
      } else if (rule.kind === 'outline') {
        results.push(checkOutline(rule, (await getInfo()).outline));
      } else if (rule.kind === 'tableLabels') {
        const labels = args.labels ?? args.items ?? [];
        const allTables = await getTables();
        const checks = labels.map((entry) => {
          const item = typeof entry === 'string' ? { label: entry } : entry;
          const ordinal = item.tableOrdinal ?? args.tableOrdinal;
          const tablesToScan = allTables.filter((table) => ordinal === undefined || table.tableOrdinal === ordinal);
          const matches = [];
          for (const table of tablesToScan) for (const row of cellRows(table)) {
            for (let index = 0; index < row.cells.length; index++) {
              const cell = row.cells[index];
              if (normalizeCellText(cell.text) !== normalizeCellText(item.label)) continue;
              const value = row.cells[index + 1];
              const text = value?.text ?? '';
              const ok = Boolean(value) && (item.valueNonEmpty === false || Boolean(text.trim())) && (item.value === undefined || text.trim() === item.value) && (item.valueRegex === undefined || acceptanceRegex(item.valueRegex, 'u').test(text));
              matches.push({ tableOrdinal: table.tableOrdinal, row: row.row, labelCell: { row: cell.row, column: cell.column }, valueCell: value && { row: value.row, column: value.column, text }, ok });
            }
          }
          return { label: item.label, found: matches.length > 0, ok: matches.some((match) => match.ok), matches };
        });
        const passed = checks.every((check) => check.ok);
        results.push(acceptanceResult(rule, passed ? 'passed' : 'failed', passed ? 'Table label and adjacent value conditions passed.' : 'Table label or value conditions failed.', { checks }));
      } else if (rule.kind === 'numbering') {
        results.push(checkNumbering(rule, await getBlocks()));
      } else if (rule.kind === 'captions') {
        const exact = args.exact || (context.sourceFile && args.exact !== false);
        results.push(checkCaptions(rule, await getParagraphs(), exact ? await getRender() : undefined, (await getInfo()).counts?.images));
      } else if (rule.kind === 'layout') {
        const measured = await layout(doc, { offset: 0, limit: 100, includeBlocks: false });
        const geometryOk = args.requireValidGeometry === false || measured.sections.every((section) => section.geometryStatus === 'valid');
        const pageOk = args.maxEstimatedPages === undefined || measured.totals.estimatedPages <= args.maxEstimatedPages;
        const overflowOk = args.allowOverflow === true || measured.totals.overflowSections === 0;
        const passed = geometryOk && pageOk && overflowOk;
        results.push(acceptanceResult(rule, passed ? 'passed' : 'failed', passed ? 'Layout conditions passed.' : 'Layout conditions failed.', { geometryOk, pageOk, overflowOk, totals: measured.totals, sections: measured.sections }));
      } else if (rule.kind === 'footerPageNumbers') {
        results.push(checkFooterPages(rule, await getRender()));
      } else if (rule.kind === 'pagination') {
        const exact = await getRender();
        const pageCount = exact.pdf?.pages ?? exact.pages?.length ?? 0;
        const pageOk = (args.pageCount === undefined || pageCount === args.pageCount) &&
          (args.minPages === undefined || pageCount >= args.minPages) &&
          (args.maxPages === undefined || pageCount <= args.maxPages);
        const mappingOk = args.requireMappedBlocks === false || (exact.blocks?.unmappedWordParagraphs ?? 1) === 0;
        const checks = (args.pageOf ?? []).map((entry) => {
          const match = entry.nodeId
            ? exact.blocks?.items?.find((item) => item.nodeId === entry.nodeId)
            : exact.blocks?.items?.find((item) => normalizeCellText(item.text).includes(normalizeCellText(entry.text)));
          return { ...entry, found: Boolean(match), actualPage: match?.page, ok: Boolean(match) && (entry.page === undefined || match.page === entry.page), nodeId: match?.nodeId };
        });
        const anchorsOk = checks.every((check) => check.ok);
        const passed = pageOk && mappingOk && anchorsOk;
        results.push(acceptanceResult(rule, passed ? 'passed' : 'failed', passed ? 'Exact pagination conditions passed.' : 'Exact pagination conditions failed.', { engine: exact.engine, exact: exact.exact, pageCount, pageOk, mappingOk, anchorsOk, checks, pdfSha256: exact.pdf?.sha256, sourceSha256: exact.sourceSha256 }));
      } else if (rule.kind === 'toc') {
        results.push(checkToc(rule, await getRender()));
      } else if (rule.kind === 'crossReferences') {
        results.push(checkReferences(rule, await getFields(), await getRender()));
      } else if (rule.kind === 'imageAnchors') {
        results.push(checkImages(rule, (await getRender()).images, true));
      } else if (rule.kind === 'counts') {
        const field = args.field;
        const actual = (await getInfo()).counts?.[field];
        if (!Number.isSafeInteger(actual) || actual < 0) {
          results.push(acceptanceResult(rule, 'unknown', `Count field ${field} is unavailable.`));
          continue;
        }
        const passed = (args.expect === undefined || actual === args.expect) && (args.min === undefined || actual >= args.min) && (args.max === undefined || actual <= args.max);
        results.push(acceptanceResult(rule, passed ? 'passed' : 'failed', passed ? `Count ${field} passed.` : `Count ${field} failed.`, { field, actual, expect: args.expect, min: args.min, max: args.max }));
      } else if (rule.kind === 'emptyCells') {
        const allTables = await getTables();
        const selected = allTables.filter((table) => args.tableOrdinal === undefined || table.tableOrdinal === args.tableOrdinal);
        const empty = selected.flatMap((table) => (table.cells ?? []).filter((cell) => cell.empty).map((cell) => ({ tableOrdinal: table.tableOrdinal, row: cell.row, column: cell.column })));
        const max = args.max ?? 0;
        const missing = args.tableOrdinal !== undefined && !selected.length;
        const passed = !missing && empty.length <= max;
        const message = missing ? 'The requested table is absent.' : passed ? 'Empty-cell count passed.' : 'Too many empty cells were found.';
        results.push(acceptanceResult(rule, passed ? 'passed' : 'failed', message, {
          tableOrdinal: args.tableOrdinal, tablesScanned: selected.length, totalTables: allTables.length,
          emptyCount: empty.length, max, examples: empty,
        }));
      } else if (rule.kind === 'dateOrder') {
        const allTables = await getTables();
        const selected = allTables.find((table) => table.tableOrdinal === args.tableOrdinal);
        if (!selected) {
          results.push(acceptanceResult(rule, 'failed', 'The requested date-order table is absent.', {
            tableOrdinal: args.tableOrdinal, totalTables: allTables.length,
          }));
          continue;
        }
        results.push(checkDates(rule, selected, cellRows(selected)));
      } else if (rule.kind === 'paragraphFormat') {
        results.push(checkParagraphFormat(rule, await getParagraphs()));
      } else if (rule.kind === 'tableStructure') {
        const allTables = await getTables();
        const items = args.items ?? [];
        if (!Array.isArray(items) || !items.length) {
          results.push(acceptanceResult(rule, 'unknown', 'No table structure conditions were supplied.'));
          continue;
        }
        const headerPackage = items.some((entry) => typeof entry === 'object' && entry.repeatHeaderRows !== undefined)
          ? await getPackage() : undefined;
        const checks = items.map((entry) => {
          const expected = typeof entry === 'number' ? { tableOrdinal: entry } : entry;
          const table = allTables.find((item) => item.tableOrdinal === expected.tableOrdinal);
          if (!table) return { tableOrdinal: expected.tableOrdinal, found: false, ok: false };
          let repeatHeaders;
          if (expected.repeatHeaderRows !== undefined) {
            const xmlTable = xmlTables(headerPackage)[expected.tableOrdinal];
            if (!xmlTable) repeatHeaders = { missing: true };
            else {
              const rows = xmlChildren(xmlTable, 'tr');
              const actualRows = rows.flatMap((row, index) => {
                const mark = xmlChild(xmlChild(row, 'trPr'), 'tblHeader');
                return mark && !['false', 'off', '0'].includes(String(xmlAttr(mark, 'val') ?? 'true')) ? [index] : [];
              });
              repeatHeaders = { actual: actualRows, expected: expected.repeatHeaderRows,
                ok: actualRows.length === expected.repeatHeaderRows.length &&
                  actualRows.every((index, position) => index === [...expected.repeatHeaderRows].sort((a, b) => a - b)[position]) };
            }
          }
          const requiredCells = (expected.cells ?? []).map((cell) => {
            const actual = table.cells?.find((item) => item.row === cell.row && item.column === cell.column);
            const text = actual?.text ?? '';
            const ok = Boolean(actual) && (cell.text === undefined || text.trim() === cell.text) && (cell.valueRegex === undefined || acceptanceRegex(cell.valueRegex, 'u').test(text));
            return { ...cell, found: Boolean(actual), actual: actual && { text, rowspan: actual.rowspan, colspan: actual.colspan }, ok };
          });
          const emptyOk = expected.maxEmptyCells === undefined || table.emptyCells <= expected.maxEmptyCells;
          const coverageOk = expected.minCoverage === undefined || table.coverage >= expected.minCoverage;
          const ok = (expected.rows === undefined || table.rows === expected.rows) &&
            (expected.columns === undefined || table.columns === expected.columns) &&
            (expected.minCells === undefined || table.cellCount >= expected.minCells) &&
            emptyOk && coverageOk && requiredCells.every((cell) => cell.ok) &&
            (repeatHeaders === undefined || repeatHeaders.ok);
          return { tableOrdinal: expected.tableOrdinal, found: true, actual: { rows: table.rows, columns: table.columns, cellCount: table.cellCount, emptyCells: table.emptyCells, coverage: table.coverage }, emptyOk, coverageOk, cells: requiredCells, ...(repeatHeaders && { repeatHeaders }), ok };
        });
        const failed = checks.some((check) => !check.ok && !check.repeatHeaders?.missing);
        const unknown = checks.some((check) => check.repeatHeaders?.missing);
        const status = failed ? 'failed' : unknown ? 'unknown' : 'passed';
        results.push(acceptanceResult(rule, status, 'Table structure conditions ' + status + '.', { checks }));
      } else if (rule.kind === 'fieldIntegrity') {
        const fields = await getFields();
        const types = (args.types ?? args.fieldTypes ?? []).map((type) => String(type).toUpperCase());
        const selected = fields.filter((field) => !types.length || types.includes(field.fieldType));
        const unresolved = selected.filter((field) => (args.requireComplete !== false && !field.complete) || (args.requireCached !== false && !field.cached) || (args.requireListed === true && field.target && !field.listed));
        const countOk = (args.min === undefined || selected.length >= args.min) && (args.max === undefined || selected.length <= args.max);
        const passed = selected.length > 0 && countOk && unresolved.length <= (args.maxUnresolved ?? 0);
        results.push(acceptanceResult(rule, passed ? 'passed' : selected.length ? 'failed' : 'unknown', passed ? 'Field integrity conditions passed.' : selected.length ? 'Field integrity conditions failed.' : 'No matching fields were found.', { count: selected.length, countOk, unresolved: unresolved.length, fields: unresolved }));
      } else if (rule.kind === 'mediaAccessibility') {
        const exact = args.exact !== false || args.requireSamePage === true || args.requireCaptionBelow === true;
        const images = await (exact ? exactMedia() : sdkMedia());
        results.push(checkImages(rule, images, exact));
      } else if (rule.kind === 'citationCoverage') {
        results.push(checkCitations(rule, await getFields(), await getBlocks(), args.requireSuperscript ? await getPackage() : undefined));
      } else if (rule.kind === 'listIntegrity') {
        const allLists = await getLists();
        const selected = allLists.filter((item) =>
          (args.listId === undefined || item.listId === args.listId) &&
          (args.kind === undefined || item.kind === args.kind) &&
          (args.level === undefined || item.level === args.level),
        );
        const levelMismatches = selected.filter((item) => !Array.isArray(item.path) || item.path.length - 1 !== item.level);
        const levelJumps = [];
        for (let index = 1; index < selected.length; index++) {
          const previous = selected[index - 1];
          const current = selected[index];
          if (previous.listId === current.listId && current.level > previous.level + 1)
            levelJumps.push({ from: previous.nodeId, to: current.nodeId, previousLevel: previous.level, level: current.level });
        }
        const itemChecks = (args.items ?? []).map((entry) => {
          const expected = typeof entry === 'string' ? { text: entry } : entry;
          const matches = selected.filter((item) =>
            (expected.text === undefined || (expected.regex ? acceptanceRegex(expected.text, 'u').test(item.text) : item.text.includes(expected.text))) &&
            (expected.level === undefined || item.level === expected.level) &&
            (expected.kind === undefined || item.kind === expected.kind) &&
            (expected.marker === undefined || item.marker === expected.marker),
          );
          return { text: expected.text, level: expected.level, kind: expected.kind, marker: expected.marker, found: matches.length > 0, nodes: matches.slice(0, 10).map((item) => item.nodeId) };
        });
        const countOk = (args.minItems === undefined || selected.length >= args.minItems) && (args.maxItems === undefined || selected.length <= args.maxItems);
        const levelsOk = args.requireContiguousLevels === false || levelMismatches.length === 0 && levelJumps.length === 0;
        const itemsOk = itemChecks.every((check) => check.found);
        const passed = selected.length > 0 && countOk && levelsOk && itemsOk;
        results.push(acceptanceResult(rule, passed ? 'passed' : selected.length ? 'failed' : 'unknown', passed ? 'List integrity conditions passed.' : selected.length ? 'List integrity conditions failed.' : 'No list items were found.', { itemCount: selected.length, countOk, levelsOk, levelMismatches, levelJumps, itemChecks, sequences: [...new Set(selected.map((item) => item.listId))] }));
      } else if (rule.kind === 'sectionGeometry') {
        results.push(checkSections(rule, await getSections()));
      }
    } catch (error) {
      results.push(acceptanceResult(rule, 'unknown', error.message, {
        code: error.code ?? 'RULE_ERROR', ...(error.details?.coverage && { coverage: error.details.coverage }),
      }));
    }
  }
  const passed = results.filter((result) => result.status === 'passed').length;
  const failed = results.filter((result) => result.status === 'failed').length;
  const unknown = results.filter((result) => result.status === 'unknown').length;
  return {
    ok: failed === 0 && unknown === 0,
    passed,
    failed,
    unknown,
    results: results.map((rule) => projectRule(rule, input)),
  };
}

async function references(doc, input) {
  const targets = new Set();
  for await (const batch of pages((w) => doc.bookmarks.list(w))) {
    for (const item of batch.items) targets.add(item.name);
  }
  const fields = [];
  const raw = new Map();
  const key = (story, block, code) => JSON.stringify([story, block, code?.trim()]);
  for await (const batch of pages((w) => doc.fields.list(w))) {
    for (const story of batch.stories ?? []) {
      for (const f of story.fields) {
        const id = key(story.storyId, f.paraId, f.instructionText);
        if (!raw.has(id)) raw.set(id, new Map());
        raw.get(id).set(f.fieldNodeId, f);
      }
    }
    fields.push(...batch.items.filter((f) => ['REF', 'PAGEREF', 'NOTEREF'].includes(f.fieldType)));
  }
  const rows = fields.map(({ id, fieldType, address: { storyId, blockId }, instruction, resolvedText }) => {
    const match = /^\s*(?:REF|PAGEREF|NOTEREF)\s+(?:"([^"]+)"|([^\s\\"]+))(?=\s|$)/i.exec(instruction);
    const target = match?.[1] ?? match?.[2];
    const records = raw.get(key(storyId, blockId, instruction));
    const stored = records?.size === 1 ? records.values().next().value : undefined;
    return {
      id,
      fieldType,
      storyId,
      blockId,
      target,
      listed: target ? targets.has(target) : undefined,
      resolvedText,
      cached: stored?.resultText,
      complete: stored?.complete,
      ambiguousCache: records?.size > 1 || undefined,
    };
  });
  return {
    unlisted: rows.filter((r) => r.listed === false).length,
    unparsed: rows.filter((r) => r.listed === undefined).length,
    ...page(rows, input),
  };
}


function textLength(value) {
  return typeof value === 'string' ? [...value].length : 0;
}

function sectionFor(sections, ordinal) {
  return (
    sections.find(
      ({ range }) => ordinal >= range.startParagraphIndex && ordinal <= range.endParagraphIndex,
    ) ?? sections.at(-1)
  );
}


function layoutMetrics(block, node, section) {
  const paragraph = node?.paragraph ?? node?.heading;
  const resolved = paragraph?.resolved ?? {};
  const run = paragraph?.resolvedRun ?? {};
  const fontSize = Number(run.fontSize) > 0 ? Number(run.fontSize) : 11;
  const line = Number(resolved.spacing?.line) > 0 ? Number(resolved.spacing.line) : 1.15;
  const before = Number(resolved.spacing?.before) || 0;
  const after = Number(resolved.spacing?.after) || 0;
  const width = section?.usable?.widthPt ?? 468;
  const charsPerLine = Math.max(1, Math.floor(width / Math.max(fontSize * 0.55, 1)));
  const length = textLength(block.text);
  const estimatedLines = block.nodeType === 'table' ? Math.max(1, Math.ceil(length / charsPerLine)) : Math.max(1, Math.ceil(length / charsPerLine));
  const estimatedHeightPt = estimatedLines * fontSize * line + before + after;
  const flow = Object.fromEntries(
    ['keepWithNext', 'keepLinesTogether', 'pageBreakBefore', 'widowControl'].flatMap((key) =>
      paragraph?.resolved?.[key] === undefined ? [] : [[key, paragraph.resolved[key]]],
    ),
  );
  return {
    textLength: length,
    fontSizePt: fontSize,
    lineMultiplier: line,
    estimatedLines,
    estimatedHeightPt: Math.round(estimatedHeightPt * 100) / 100,
    flow,
    evidence: 'sdk-resolved-estimate',
  };
}

async function layout(doc, input) {
  const [{ items: sections }, blocks] = await Promise.all([
    collect((window) => doc.sections.list(window)),
    collectBlocks(doc),
  ]);
  const model = await doc.get({ options: { includeResolved: true, includeProvenance: false } });
  const paragraphs = paragraphNodes(model);
  const normalized = sections.map((section) => {
    const pageSetup = section.pageSetup ?? {};
    const margins = section.margins ?? {};
    const widthPt = Number(pageSetup.width || 0) * 72;
    const heightPt = Number(pageSetup.height || 0) * 72;
    const left = Number(margins.left || 0) * 72;
    const right = Number(margins.right || 0) * 72;
    const top = Number(margins.top || 0) * 72;
    const bottom = Number(margins.bottom || 0) * 72;
    const gutter = Number(margins.gutter || 0) * 72;
    const columns = Number(section.columns?.count || 1);
    const gap = Number(section.columns?.gap || 0) * 72;
    const usableWidth = widthPt - left - right - gutter;
    const usableHeight = heightPt - top - bottom;
    return {
      id: section.id,
      index: section.index,
      range: section.range,
      pageSetup,
      margins,
      columns: { count: columns, gapPt: gap },
      usable: {
        widthPt: Math.round((usableWidth / columns) * 100) / 100,
        heightPt: Math.round(usableHeight * 100) / 100,
      },
      geometryStatus: usableWidth > 0 && usableHeight > 0 ? 'valid' : 'invalid',
    };
  });
  const summaries = blocks.map((block) => {
    const section = sectionFor(normalized, block.ordinal);
    const metrics = layoutMetrics(block, paragraphs.get(block.nodeId), section);
    return {
      ordinal: block.ordinal,
      nodeId: block.nodeId,
      nodeType: block.nodeType,
      sectionId: section?.id,
      ...metrics,
      ...(input.includeBlocks && { textPreview: typeof block.text === 'string' ? block.text.slice(0, 160) : undefined }),
    };
  });
  const bySection = normalized.map((section) => {
    const rows = summaries.filter((row) => row.sectionId === section.id);
    const heightPt = rows.reduce((sum, row) => sum + row.estimatedHeightPt, 0);
    return {
      ...section,
      blockCount: rows.length,
      estimatedLines: rows.reduce((sum, row) => sum + row.estimatedLines, 0),
      estimatedHeightPt: Math.round(heightPt * 100) / 100,
      estimatedPages: section.usable.heightPt > 0 ? Math.max(1, Math.ceil(heightPt / section.usable.heightPt)) : null,
      overflowEstimate: section.usable.heightPt > 0 && heightPt > section.usable.heightPt,
    };
  });
  const issues = [];
  for (const section of bySection) if (section.geometryStatus === 'invalid') issues.push({ type: 'invalid-section-geometry', sectionId: section.id });
  for (const row of summaries) {
    if (row.flow.keepWithNext && row.estimatedHeightPt > (bySection.find((s) => s.id === row.sectionId)?.usable.heightPt ?? Infinity))
      issues.push({ type: 'flow-exceeds-section', nodeId: row.nodeId, sectionId: row.sectionId });
  }
  return {
    basis: 'DOCX structure and resolved SDK properties',
    estimation: { unit: 'pt', pageUnit: 'estimated', characterWidth: 'fontSizePt * 0.55' },
    sections: bySection,
    blocks: input.includeBlocks ? page(summaries, input) : undefined,
    totals: {
      blocks: summaries.length,
      sections: bySection.length,
      estimatedPages: bySection.reduce((sum, section) => sum + (section.estimatedPages ?? 0), 0),
      overflowSections: bySection.filter((section) => section.overflowEstimate).length,
    },
    issues,
  };
}

function relationNode(nodes, id, type, data) {
  if (!nodes.has(id)) nodes.set(id, { ...data, type, id });
}

function relationEdge(edges, source, target, type, status = 'resolved', data) {
  edges.push({ source, target, type, status, ...data });
}

async function optionalList(fn, diagnostics, name) {
  try {
    const first = await fn({ offset: 0, limit: 100 });
    if (!first.page && Array.isArray(first.items) && (first.total ?? first.items.length) === first.items.length && !first.hasMore && first.next == null)
      return first.items;
    return (await collect((w) => w.offset ? fn(w) : first)).items;
  } catch (error) {
    diagnostics.push({ operation: name, code: error.code ?? 'UNAVAILABLE' });
    return [];
  }
}

async function relations(doc, input) {
  const diagnostics = [];
  const nodes = new Map();
  const edges = [];
  const bookmarks = await optionalList((w) => doc.bookmarks.list(w), diagnostics, 'bookmarks.list');
  const fields = await optionalList((w) => doc.fields.list(w), diagnostics, 'fields.list');
  const crossRefs = await optionalList((w) => doc.crossRefs.list(w), diagnostics, 'crossRefs.list');
  const captions = await optionalList((w) => doc.captions.list(w), diagnostics, 'captions.list');
  const tocs = await optionalList((w) => doc.toc.list(w), diagnostics, 'toc.list');
  const citations = await optionalList((w) => doc.citations.list(w), diagnostics, 'citations.list');
  const sources = await optionalList((w) => doc.citations.sources.list(w), diagnostics, 'citations.sources.list');
  const hyperlinks = await optionalList((w) => doc.hyperlinks.list(w), diagnostics, 'hyperlinks.list');
  const images = await optionalList((w) => doc.images.list(w), diagnostics, 'images.list');
  const sections = await optionalList((w) => doc.sections.list(w), diagnostics, 'sections.list');
  const bookmarkNames = new Set(bookmarks.map((item) => item.name));
  for (const item of bookmarks) relationNode(nodes, `bookmark:${item.name}`, 'bookmark', input.includeData ? item : { name: item.name });
  for (const item of sections) relationNode(nodes, `section:${item.id}`, 'section', input.includeData ? item : { index: item.index });
  for (const item of fields) {
    const fieldId = item.id ?? item.fieldNodeId;
    if (!fieldId) continue;
    const source = `field:${fieldId}`;
    relationNode(nodes, source, 'field', input.includeData ? item : { instruction: item.instruction, resolvedText: item.resolvedText });
    const targetName = fieldTarget(item.instruction);
    if (targetName) {
      const target = `bookmark:${targetName}`;
      relationEdge(edges, source, target, 'references', bookmarkNames.has(targetName) ? 'resolved' : 'unresolved', { fieldType: item.fieldType });
    }
  }
  for (const item of crossRefs) {
    const source = `crossRef:${item.id}`;
    relationNode(nodes, source, 'crossRef', input.includeData ? item : { resolvedText: item.resolvedText });
    const targetName = item.target?.name ?? fieldTarget(item.instruction);
    if (targetName) relationEdge(edges, source, `bookmark:${targetName}`, 'references', bookmarkNames.has(targetName) ? 'resolved' : 'unresolved');
  }
  for (const item of captions) {
    const source = `caption:${item.id}`;
    relationNode(nodes, source, 'caption', input.includeData ? item : { label: item.label, number: item.number });
    const blockId = item.address?.nodeId;
    if (blockId) relationEdge(edges, source, `block:${blockId}`, 'located-at');
  }
  for (const item of tocs) relationNode(nodes, `toc:${item.id}`, 'toc', input.includeData ? item : { entryCount: item.entryCount });
  for (const item of citations) {
    const source = `citation:${item.id}`;
    relationNode(nodes, source, 'citation', input.includeData ? item : { displayText: item.displayText });
    for (const sourceId of item.sourceIds ?? []) relationEdge(edges, source, `citationSource:${sourceId}`, 'uses-source');
  }
  const sourceIds = new Set();
  for (const item of sources) {
    const id = item.id ?? item.tag ?? item.sourceId;
    if (!id) continue;
    sourceIds.add(String(id));
    relationNode(nodes, `citationSource:${id}`, 'citationSource', input.includeData ? item : {});
  }
  for (const item of hyperlinks) {
    const source = `hyperlink:${item.id}`;
    relationNode(nodes, source, 'hyperlink', input.includeData ? item : { text: item.text });
    const anchor = item.properties?.anchor;
    if (anchor) relationEdge(edges, source, `bookmark:${anchor}`, 'links-to', bookmarkNames.has(anchor) ? 'resolved' : 'unresolved');
  }
  for (const item of images) {
    const source = `image:${item.sdImageId}`;
    relationNode(nodes, source, 'image', input.includeData ? item : { properties: item.properties });
    if (item.anchorRef?.blockId) relationEdge(edges, source, `block:${item.anchorRef.blockId}`, 'located-at');
    if (item.properties?.hasCaption) relationEdge(edges, source, `caption:${item.anchorRef?.blockId}`, 'has-caption', 'inferred');
  }
  if (citations.length && !sources.length) diagnostics.push({ operation: 'citations.sources.list', code: 'SOURCE_INVENTORY_EMPTY' });
  for (const edge of edges) {
    if (edge.type !== 'uses-source') continue;
    if (!sourceIds.size) edge.status = 'unverified';
    else if (!sourceIds.has(edge.target.slice('citationSource:'.length))) edge.status = 'unresolved';
  }
  const kind = input.kind;
  const filteredNodes = [...nodes.values()].filter((node) => !kind || node.type === kind);
  const allowed = new Set(filteredNodes.map((node) => node.id));
  const filteredEdges = edges.filter((edge) => !kind || allowed.has(edge.source) || allowed.has(edge.target));
  const unresolved = filteredEdges.filter((edge) => edge.status === 'unresolved');
  const unverified = filteredEdges.filter((edge) => edge.status === 'unverified');
  return {
    counts: {
      nodes: filteredNodes.length,
      edges: filteredEdges.length,
      unresolved: unresolved.length,
      unverified: unverified.length,
      bookmarks: bookmarks.length,
      fields: fields.length,
      captions: captions.length,
      citations: citations.length,
      images: images.length,
      hyperlinks: hyperlinks.length,
    },
    nodes: page(filteredNodes, input),
    edges: page(filteredEdges, input),
    unresolved: unresolved.slice(0, 25),
    diagnostics,
  };
}

async function repairPlan(doc, input) {
  const keys = input.keys ?? Object.keys(input.where ?? {});
  if (!keys.length) fail('MISSING_PARAMETER', 'repairPlan requires keys or where properties.');
  const result = await profile(
    doc,
    { ...input, keys, anchors: true, where: input.where, offset: input.offset, limit: input.limit },
    true,
  );
  const steps = [];
  const skipped = [];
  for (const item of result.items) {
    if (!item.anchor) {
      skipped.push({ blockId: item.blockId, range: item.range, reason: 'ANCHOR_UNAVAILABLE' });
      continue;
    }
    steps.push({ op: 'format.apply', anchor: item.anchor, args: { inline: input.inline } });
  }
  return {
    operation: 'format.apply',
    source: { styleId: input.styleId, blockId: input.blockId, where: input.where, keys },
    steps,
    matched: result.total,
    generated: steps.length,
    skipped,
    evidence: {
      recoveredSelections: result.recoveredSelections,
      splitSelections: result.splitSelections,
      missing: result.missing,
      gaps: result.gaps,
    },
  };
}

function paragraphTarget(nodeId) {
  return { kind: 'block', nodeType: 'paragraph', nodeId };
}

function paragraphPatchSteps(blockId, patch) {
  const steps = [];
  const target = paragraphTarget(blockId);
  if (patch.styleId) steps.push({ op: 'styles.paragraph.setStyleRef', args: { target, styleId: patch.styleId } });
  if (patch.alignment) steps.push({ op: 'format.paragraph.setAlignment', args: { target, alignment: patch.alignment } });
  if (patch.indentation) steps.push({ op: 'format.paragraph.setIndentation', args: { target, ...patch.indentation } });
  if (patch.spacing) steps.push({ op: 'format.paragraph.setSpacing', args: { target, ...patch.spacing } });
  if (patch.keep) steps.push({ op: 'format.paragraph.setKeepOptions', args: { target, ...patch.keep } });
  if (patch.flow) steps.push({ op: 'format.paragraph.setFlowOptions', args: { target, ...patch.flow } });
  if (patch.outlineLevel !== undefined) steps.push({ op: 'format.paragraph.setOutlineLevel', args: { target, outlineLevel: patch.outlineLevel } });
  return steps;
}

async function paragraphRepairPlan(doc, input) {
  if (!Object.keys(input.patch).length) fail('MISSING_PARAMETER', 'paragraphRepairPlan requires a non-empty patch.');
  const inventory = await allParagraphs(doc, { ...input, includeProperties: true });
  const matcher = input.text ? (input.regex ? acceptanceRegex(input.text, 'u') : (value) => value.includes(input.text)) : undefined;
  const selected = inventory.items.filter((row) => {
    if (input.type && row.type !== input.type) return false;
    if (input.styleId && row.styleId !== input.styleId) return false;
    if (input.tableOrdinal !== undefined && row.tableContext?.tableOrdinal !== input.tableOrdinal) return false;
    if (matcher && !(typeof matcher === 'function' ? matcher(row.text) : matcher.test(row.text))) return false;
    return matchesProperties(row, input.where);
  });
  const pending = selected.map((row) => {
    const patch = Object.fromEntries(Object.entries(input.patch).filter(([key, value]) => {
      if (key === 'styleId') return row.styleId !== value;
      if (key === 'flow' || key === 'keep') return !matchesProperties(row.direct, value);
      return !matchesProperties(row.direct, { [key]: value });
    }));
    return { row, edits: paragraphPatchSteps(row.nodeId, patch) };
  }).filter(({ edits }) => edits.length);
  const sliced = [], steps = [];
  for (const { row, edits } of pending.slice(input.offset, input.offset + input.limit)) {
    if (steps.length + edits.length > 100) break;
    sliced.push(row);
    steps.push(...edits);
  }
  const next = input.offset + sliced.length;
  const signature = createHash('sha256').update(JSON.stringify(steps)).digest('hex');
  if (steps.length && signature === input.previousSignature) fail('NO_PROGRESS', 'The same edits are still pending. Inspect the readback before retrying.');
  return {
    operation: 'paragraph-format', signature, pending: pending.length, restartAfterEdit: 0,
    source: {
      text: input.text,
      styleId: input.styleId,
      type: input.type,
      tableOrdinal: input.tableOrdinal,
      where: input.where,
    },
    patch: input.patch,
    matched: selected.length,
    next: next < pending.length ? next : undefined,
    generated: steps.length,
    steps,
    evidence: sliced.map((row) => ({ nodeId: row.nodeId, text: row.text, styleId: row.styleId, type: row.type })),
  };
}

async function mediaRepairPlan(doc, input, context = {}) {
  const inventory = await media(doc, { ...input, includeData: true }, context);
  const steps = [];
  const skipped = [];
  for (const image of inventory.items) {
    const provided = input.descriptions?.[image.imageId];
    const description = input.altFrom === 'provided' ? provided : image.captionText;
    if ((input.onlyMissing && image.hasAlt) || (description && description === image.description)) {
      skipped.push({ imageId: image.imageId, reason: 'ALT_ALREADY_PRESENT' });
      continue;
    }
    if (!description) {
      skipped.push({ imageId: image.imageId, reason: input.altFrom === 'provided' ? 'DESCRIPTION_MISSING' : 'CAPTION_MISSING' });
      continue;
    }
    steps.push({ op: 'images.setAltText', args: { imageId: image.imageId, description } });
  }
  return {
    operation: 'images.setAltText',
    source: { exact: input.exact, onlyMissing: input.onlyMissing, altFrom: input.altFrom },
    matched: inventory.total, next: inventory.next,
    generated: steps.length,
    steps,
    skipped,
    evidence: inventory.items.map((image) => ({ imageId: image.imageId, alt: image.alt, captionText: image.captionText, hasAlt: image.hasAlt })),
  };
}

async function captionRepairPlan(doc, input, context = {}) {
  const inventory = await captions(doc, { ...input, exact: false, ...fullWindow }, context);
  const matcher = input.text ? (input.regex ? acceptanceRegex(input.text, 'u') : (value) => value.includes(input.text)) : undefined;
  const selected = inventory.items.filter((item) => {
    if (input.label && item.label.toLowerCase() !== input.label.toLowerCase()) return false;
    if (matcher && !(typeof matcher === 'function' ? matcher(String(item.text ?? '')) : matcher.test(String(item.text ?? '')))) return false;
    return matchesProperties(item, input.where);
  });
  const sliced = selected.slice(input.offset, input.offset + input.limit);
  const steps = sliced.filter((item) => item.text && item.text !== input.patch.text).map((item) => ({
    op: 'replace', anchor: { blockId: item.nodeId, text: item.text }, args: { text: input.patch.text },
  }));
  return {
    operation: 'replace',
    source: { label: input.label, text: input.text, regex: input.regex, where: input.where },
    patch: input.patch,
    matched: selected.length,
    next: input.offset + sliced.length < selected.length ? input.offset + sliced.length : undefined,
    generated: steps.length,
    steps,
    evidence: sliced.map((item) => ({ captionId: item.captionId, nodeId: item.nodeId, label: item.label, numberText: item.numberText, text: item.text })),
  };
}

async function tocRepairPlan(doc, input) {
  const inventory = await toc(doc, { exact: false, includeEntries: false, ...fullWindow });
  const selected = inventory.items.filter((item, index) => input.tableOrdinal === undefined || index === input.tableOrdinal);
  const sliced = selected.slice(input.offset, input.offset + input.limit);
  const steps = sliced.map((item) => ({ op: 'toc.update', args: { target: { kind: 'block', nodeType: 'tableOfContents', nodeId: item.nodeId }, mode: input.mode } }));
  return {
    operation: 'toc.update',
    source: { mode: input.mode, tableOrdinal: input.tableOrdinal },
    matched: selected.length,
    next: input.offset + sliced.length < selected.length ? input.offset + sliced.length : undefined,
    generated: steps.length,
    steps,
    evidence: sliced.map((item) => ({ tocId: item.tocId, nodeId: item.nodeId, entryCount: item.entryCount })),
  };
}

async function lists(doc, input) {
  const native = await listRows(doc, input.in);
  let matcher;
  if (input.text) matcher = input.regex ? acceptanceRegex(input.text, 'u') : (value) => value.includes(input.text);
  const filtered = native.filter((item) => {
    if (input.listId && item.listId !== input.listId) return false;
    if (input.kind && item.kind !== input.kind) return false;
    if (input.level !== undefined && item.level !== input.level) return false;
    if (!matcher) return true;
    return typeof matcher === 'function' ? matcher(String(item.text ?? '')) : matcher.test(String(item.text ?? ''));
  });
  const items = [];
  const diagnostics = [];
  for (const row of filtered) {
    if (input.includeState) {
      try {
        row.state = await doc.lists.getState({ target: row.address });
      } catch (error) {
        diagnostics.push({ nodeId: row.nodeId, code: error.code ?? 'STATE_UNAVAILABLE' });
      }
    }
    items.push(row);
  }
  const sequences = new Map();
  for (const item of items) {
    const sequence = sequences.get(item.listId) ?? { listId: item.listId, count: 0, kinds: new Set(), levels: new Set(), firstNodeId: item.nodeId };
    sequence.count++;
    sequence.kinds.add(item.kind);
    sequence.levels.add(item.level);
    sequences.set(item.listId, sequence);
  }
  const sequenceSummary = [...sequences.values()].map((sequence) => ({
    listId: sequence.listId,
    count: sequence.count,
    kinds: [...sequence.kinds],
    levels: [...sequence.levels].sort((a, b) => a - b),
    firstNodeId: sequence.firstNodeId,
  }));
  return {
    total: items.length,
    items: items.slice(input.offset, input.offset + input.limit),
    next: input.offset + input.limit < items.length ? input.offset + input.limit : undefined,
    sequences: sequenceSummary,
    diagnostics,
    source: 'sdk.lists.list + optional sdk.lists.getState',
  };
}

async function sections(doc, input) {
  const native = [];
  for await (const batch of pages((w) => doc.sections.list(w))) native.push(...(batch.items ?? []));
  const filtered = native.filter((item) => input.sectionIndex === undefined || item.index === input.sectionIndex);
  const items = filtered.map((item) => {
    const pageSetup = item.pageSetup ?? {};
    const margins = item.margins ?? {};
    const widthIn = Number(pageSetup.width ?? 0);
    const heightIn = Number(pageSetup.height ?? 0);
    const leftIn = Number(margins.left ?? 0);
    const rightIn = Number(margins.right ?? 0);
    const topIn = Number(margins.top ?? 0);
    const bottomIn = Number(margins.bottom ?? 0);
    const gutterIn = Number(margins.gutter ?? 0);
    const columns = item.columns ?? {};
    const count = Number(columns.count ?? 1) || 1;
    const missing = [
      ...['width', 'height'].filter((key) => !Number.isFinite(pageSetup[key])).map((key) => 'pageSetup.' + key),
      ...['top', 'right', 'bottom', 'left', 'gutter'].filter((key) => !Number.isFinite(margins[key])).map((key) => 'margins.' + key),
      ...(!Number.isInteger(columns.count) ? ['columns.count'] : []),
    ];
    const usableWidthIn = widthIn - leftIn - rightIn - gutterIn;
    const usableHeightIn = heightIn - topIn - bottomIn;
    return {
      sectionId: item.address?.sectionId ?? item.id,
      index: item.index,
      missing,
      address: item.address ?? { kind: 'section', sectionId: item.id },
      range: item.range,
      pageSetup,
      margins,
      headerFooterMargins: item.headerFooterMargins,
      columns: { ...columns, count },
      headerRefs: item.headerRefs,
      footerRefs: item.footerRefs,
      oddEvenHeadersFooters: item.oddEvenHeadersFooters === true,
      geometry: {
        widthIn,
        heightIn,
        usableWidthIn,
        usableHeightIn,
        usableColumnWidthIn: (usableWidthIn - Math.max(0, count - 1) * Number(columns.gap ?? 0)) / count,
        valid: usableWidthIn > 0 && usableHeightIn > 0,
      },
    };
  });
  return {
    total: items.length,
    items: items.slice(input.offset, input.offset + input.limit),
    next: input.offset + input.limit < items.length ? input.offset + input.limit : undefined,
    source: 'sdk.sections.list',
  };
}

async function listRepairPlan(doc, input) {
  if (!Object.keys(input.patch).length) fail('MISSING_PARAMETER', 'listRepairPlan requires a non-empty patch.');
  const inventory = await lists(doc, { ...input, ...fullWindow, includeState: false });
  const selected = inventory.items.filter((item) => matchesProperties(item, input.where));
  const budget = Math.floor(100 / Object.keys(input.patch).length);
  const sliced = selected.slice(input.offset, input.offset + Math.min(input.limit, budget));
  const steps = [];
  const conversions = new Map();
  const restarts = [];
  for (const item of sliced) {
    if (input.patch.level !== undefined && input.patch.level !== item.level)
      steps.push({ op: 'lists.setLevel', args: { target: item.address, level: input.patch.level } });
    if (input.patch.kind !== undefined && input.patch.kind !== item.kind)
      conversions.set(item.listId, { op: 'lists.setType', args: { target: item.address, kind: input.patch.kind } });
    if (input.patch.value !== undefined)
      restarts.push({ op: 'lists.setValue', args: { target: item.address, value: input.patch.value } });
  }
  // A mid-list restart may split the sequence. Convert each original sequence just once, before splitting it.
  steps.push(...conversions.values(), ...restarts);
  return {
    operation: 'lists',
    impact: await editImpact(doc, { steps }),
    source: { listId: input.listId, text: input.text, kind: input.kind, level: input.level, where: input.where },
    patch: input.patch,
    matched: selected.length,
    next: input.offset + sliced.length < selected.length ? input.offset + sliced.length : undefined,
    generated: steps.length,
    steps,
    evidence: sliced.map((item) => ({ nodeId: item.nodeId, listId: item.listId, text: item.text, marker: item.marker, level: item.level, kind: item.kind })),
  };
}

async function sectionRepairPlan(doc, input) {
  if (!input.patch.margins && !input.patch.columns) fail('MISSING_PARAMETER', 'sectionRepairPlan requires margins or columns.');
  const inventory = await sections(doc, fullWindow);
  const selected = inventory.items.filter((item) =>
    (input.sectionIndex === undefined || item.index === input.sectionIndex) && matchesProperties(item, input.where),
  );
  const budget = Math.floor(100 / Object.keys(input.patch).length);
  const sliced = selected.slice(input.offset, input.offset + Math.min(input.limit, budget));
  const steps = [];
  for (const item of sliced) {
    if (input.patch.margins) steps.push({ op: 'sections.setPageMargins', args: { target: item.address, ...input.patch.margins } });
    if (input.patch.columns) steps.push({ op: 'sections.setColumns', args: { target: item.address, ...input.patch.columns } });
  }
  return {
    operation: 'sections',
    impact: await editImpact(doc, { steps }),
    source: { sectionIndex: input.sectionIndex, where: input.where },
    patch: input.patch,
    matched: selected.length,
    next: input.offset + sliced.length < selected.length ? input.offset + sliced.length : undefined,
    generated: steps.length,
    steps,
    evidence: sliced.map((item) => ({ sectionId: item.sectionId, index: item.index, geometry: item.geometry, margins: item.margins, columns: item.columns })),
  };
}

async function paragraph(doc, { blockId }) {
  const model = await doc.get({ options: { includeResolved: true, includeProvenance: true } });
  const matches = [];
  function visit(part) {
    if (!part || typeof part !== 'object') return;
    if (part.paragraphIds?.paraId === blockId && (part.paragraph || part.heading)) matches.push(part);
    for (const [key, value] of Object.entries(part)) {
      if (key !== 'inlines') visit(value);
    }
  }
  visit(model.body);
  if (!matches.length) fail('TARGET_MISSING', 'No body paragraph with this ID.');
  if (matches.length > 1) fail('AMBIGUOUS_TARGET', 'Multiple body paragraphs have this ID.');
  const node = matches[0];
  const { level, styleRef, props, resolved } = node.paragraph ?? node.heading;
  const style = styleRef && model.styles?.paragraph?.[styleRef];
  return {
    blockId,
    kind: node.kind,
    level,
    styleId: styleRef,
    direct: props ?? {},
    resolved,
    styleProperties: style?.resolved,
    defaults: model.docDefaults?.paragraph,
  };
}

export const readers = {
  'sections.splitDocument': splitDocument,
  'verse.editImpact': editImpact,
  'verse.paragraph': paragraph,
  'verse.style': async (doc, { id, type }) => {
    const model = await doc.get({ options: { includeResolved: true, includeProvenance: true } });
    const styles = model.styles?.[type];
    if (!styles || !Object.hasOwn(styles, id)) fail('STYLE_MISSING', type + ' ' + id);
    const style = styles[id];
    const sources = (group) =>
      Object.fromEntries(
        Object.entries(group ?? {}).map(([name, { source, sourceRef, chain }]) => [name, { source, sourceRef, chain }]),
      );
    return { id, type, ...style, provenance: sources(style.provenance), runProvenance: sources(style.runProvenance) };
  },
  'verse.overview': async (doc, input) => {
    const { counts, outline } = await doc.info();
    return { counts, outline: page(outline, input) };
  },
  'verse.find': find,
  'verse.format': format,
  // Keep the reader context separate from the internal individual-ranges flag.
  // bindDocument passes context as the third reader argument.
  'verse.profile': (doc, input) => profile(doc, input, false),
  'verse.ranges': (doc, input) => profile(doc, input, true),
  'verse.table': table,
  'verse.references': references,
  'verse.layout': layout,
  'verse.render': render,
  'verse.relations': relations,
  'verse.repairPlan': repairPlan,
  'verse.extractStyleProfile': async (_, input, context) => extractStyleProfile(await readPackage(context), input),
  'verse.profileToRules': (_, input) => profileToRules(input),
  'verse.thesisPlan': (_, input) => compileThesisPlan(input),
  'verse.content': content,
  'verse.paragraphs': paragraphInventory,
  'verse.fields': fieldInventory,
  'verse.media': media,
  'verse.captions': captions,
  'verse.toc': toc,
  'verse.crossReferences': crossReferences,
  'verse.tables': tables,
  'verse.acceptance': acceptance,
  'verse.submissionCheck': async (doc, input, context) => {
    const { engine, pdf, ...profile } = input;
    const compiled = compileProfile(profile);
    const rows = compiled.rules.length
      ? (await acceptance(doc, { engine, pdf, rules: compiled.rules, includeEvidence: true }, context)).results : [];
    return profileResult(compiled, rows);
  },
  'verse.paragraphRepairPlan': paragraphRepairPlan,
  'verse.mediaRepairPlan': mediaRepairPlan,
  'verse.captionRepairPlan': captionRepairPlan,
  'verse.tocRepairPlan': tocRepairPlan,
  'verse.lists': lists,
  'verse.sections': sections,
  'verse.listRepairPlan': listRepairPlan,
  'verse.sectionRepairPlan': sectionRepairPlan,
};
