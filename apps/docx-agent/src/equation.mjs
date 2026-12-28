import { convertMath, mathKey, mathML } from './math-conversion.mjs';
import { SaxesParser } from 'saxes';
import { z } from 'zod';

export const namespaces = {
  m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
};
const tag = (name, body) => '<m:' + name + '>' + body + '</m:' + name + '>';
function mathText(text) {
  if (!text.trim() || /[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(text)) throw new Error('Invalid math text.');
  return tag('t', text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;'));
}

// 仅重建受支持的数学节点，不引入任意文档标记或外部依赖。
const layouts = { r: 't', f: 'num den', sSub: 'e sub', sSup: 'e sup', sSubSup: 'e sub sup', rad: 'deg e' };
function ommlMath(source) {
  if (/<[!?]/u.test(source)) throw new Error('Expected a single OMML expression.');
  const tree = { elements: [] };
  const stack = [tree];
  const parser = new SaxesParser();
  parser.on('opentag', ({ name, attributes }) => {
    if (stack.length > 65) throw new Error('OMML nesting limit exceeded.');
    const node = { type: 'element', name, attributes, elements: [] };
    stack.at(-1).elements.push(node);
    stack.push(node);
  });
  parser.on('closetag', () => stack.pop());
  parser.on('text', (text) => {
    const parent = stack.at(-1);
    if (parent.name === 'm:t' || text.trim()) parent.elements.push({ type: 'text', text });
  });
  parser.write(source).close();
  const { elements } = tree;
  if (elements.length !== 1 || elements[0].name !== 'm:oMath') throw new Error('Expected m:oMath.');
  function render(node, depth) {
    if (depth > 64 || node.type !== 'element' || !node.name.startsWith('m:')) throw new Error('Invalid OMML node.');
    const name = node.name.slice(2);
    for (const [key, value] of Object.entries(node.attributes ?? {})) {
      if (depth === 0 && key === 'xmlns:m' && value === namespaces.m) continue;
      if (name === 't' && key === 'xml:space' && value === 'preserve') continue;
      throw new Error('Unsupported OMML attribute.');
    }
    const parts = node.elements ?? [];
    if (name === 't') {
      if (parts.length !== 1 || parts[0].type !== 'text') throw new Error('Expected m:t text.');
      return mathText(parts[0].text);
    }
    if (Object.hasOwn(layouts, name)) {
      if (parts.map((p) => p.name).join(' ') !== 'm:' + layouts[name].replaceAll(' ', ' m:'))
        throw new Error('Invalid m:' + name + ' arguments.');
    } else if (!parts.length || parts.some((p) => !Object.hasOwn(layouts, p.name?.slice(2)))) {
      throw new Error('Unsupported or empty OMML expression.');
    }
    return tag(name, parts.map((p) => render(p, depth + 1)).join(''));
  }
  return render(elements[0], 0);
}

const id = z.string().min(1);
export function mathValue(args, converted) {
  if (args.omml !== undefined) return ommlMath(args.omml);
  const value = converted.get(mathKey(args));
  if (!value) throw new Error('Missing preflight conversion.');
  return value;
}
export const equationArgs = z.strictObject({
  latex: id.max(2048).optional().describe('Temml math without delimiters. Supports fractions, scripts, functions, dots, sums, text, matrices, cases and aligned equations.'),
  omml: id.max(65536).optional().describe('One m:oMath: runs, fractions, scripts or radicals; no Word content.'),
  number: z.string().regex(/^\d{1,8}(?:[-.]\d{1,8}){0,3}$/u).optional().describe('Static label, e.g. 1-1 becomes （1-1）.'),
  alignment: z.enum(['left', 'center', 'right']).optional().describe('Paragraph only. Default: center.'),
  styleId: id.optional().describe('Paragraph style for display math.'),
  firstLine: z.int().nonnegative().optional().describe('Display first-line indentation in twips. Default: 0.'),
  spacing: z.strictObject({ line: z.int().positive(), lineRule: z.enum(['auto', 'exact', 'atLeast']) }).optional()
    .describe('Display spacing. Default: inherit. auto uses 240 per line, exact/atLeast use twips.'),
  target: z.strictObject({ kind: z.literal('block'), nodeType: z.enum(['paragraph', 'heading', 'listItem', 'table']), nodeId: id }).optional(),
  placement: z.enum(['before', 'after']).optional(),
  inline: z.strictObject({ blockId: id, offset: z.int().nonnegative() }).optional().describe('Collapsed text position in a body block.'),
}).superRefine((args, ctx) => {
  const { latex, omml, target, placement, inline, alignment, number } = args;
  if ((latex === undefined) === (omml === undefined))
    return ctx.addIssue({ code: 'custom', message: 'Supply exactly one of latex or omml.' });
  if (inline && (target || placement || alignment || number || args.styleId || args.spacing || args.firstLine != null))
    return ctx.addIssue({ code: 'custom', message: 'Inline math cannot have paragraph settings or a number.' });
  if (placement && !target) return ctx.addIssue({ code: 'custom', message: 'Placement requires a block target.' });
  if (latex?.length > 2048 || omml?.length > 65536) return;
  try {
    if (latex !== undefined) mathML(latex, !inline);
    else ommlMath(omml);
  } catch (error) {
    ctx.addIssue({ code: 'custom', path: [latex === undefined ? 'omml' : 'latex'], message: error.message });
  }
});

export async function insertEquation(doc, { expectedRevision, ...input }, converted) {
  const args = equationArgs.parse(input);
  const { inline, target, placement = 'after', number, alignment = 'center' } = args;
  const value = mathValue(args, converted ?? await convertMath([args]));
  const insert = (position, revision) => {
    const point = { kind: 'text', ...position };
    return doc.insert({ type: 'ooxml', namespaces, value, expectedRevision: revision,
      target: { kind: 'selection', start: point, end: point } });
  };
  if (inline) return insert(inline, expectedRevision);

  // 共享文档只接受单段选区中的完整公式。段落和编号由 SDK 创建，不拼接到数学 XML 中。
  const created = await doc.create.paragraph({ expectedRevision,
    ...(target && { at: { kind: placement, target } }), ...(args.styleId && { styleId: args.styleId }), ...(number && { text: '（' + number + '）' }) });
  if (!created.success || !created.paragraph) return created;
  const partial = { paragraph: created.paragraph, aligned: false };
  try {
    const revision = String(created.evaluatedRevision);
    const aligned = await doc.format.paragraph.setAlignment({ expectedRevision: revision, target: created.paragraph, alignment });
    if (!aligned.success) throw Object.assign(new Error('Equation alignment failed.'), { code: 'OPERATION_FAILED' });
    partial.aligned = true;
    const current = String((await doc.info()).revision);
    if (current !== String(Number(revision) + 1) && current !== revision)
      throw Object.assign(new Error('Concurrent change during equation insertion.'), { code: 'STALE_REVISION' });
    let next = current;
    for (const [method, patch] of [['setIndentation', { firstLine: args.firstLine ?? 0 }], ['setSpacing', args.spacing]]) {
      if (!patch) continue;
      const receipt = await doc.format.paragraph[method]({ expectedRevision: next, target: created.paragraph, ...patch });
      if (!receipt.success) throw new Error('Equation formatting failed: ' + method + ' ' + JSON.stringify(receipt.failure));
      const actual = String((await doc.info()).revision);
      if (actual !== next && actual !== String(Number(next) + 1)) throw new Error('Concurrent change during equation formatting.');
      next = actual;
    }
    return await insert({ blockId: created.paragraph.nodeId, offset: 0 }, next);
  } catch (error) {
    throw Object.assign(error, { details: { ...error.details, partialEquation: partial } });
  }
}
