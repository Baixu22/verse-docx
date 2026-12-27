import { SaxesParser } from 'saxes';
import { z } from 'zod';

const namespaces = {
  m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
};
const tag = (name, body) => '<m:' + name + '>' + body + '</m:' + name + '>';
const radical = (body) => tag('rad', '<m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>' + tag('e', body));

function mathText(text) {
  if (!text.trim() || /[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(text)) throw new Error('Invalid math text.');
  return tag('t', text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;'));
}

const symbols = {
  alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', epsilon: 'ϵ', theta: 'θ', lambda: 'λ', mu: 'μ',
  pi: 'π', rho: 'ρ', sigma: 'σ', phi: 'ϕ', omega: 'ω', Delta: 'Δ', Sigma: 'Σ', Omega: 'Ω',
  cdot: '⋅', times: '×', div: '÷', pm: '±', le: '≤', leq: '≤', ge: '≥', geq: '≥', neq: '≠',
  approx: '≈', infty: '∞', partial: '∂', nabla: '∇', to: '→', sum: '∑', prod: '∏', int: '∫',
};

// 只接受明确支持的数学语法，不把未知命令降级为普通文本。
function latexMath(source) {
  const tokens = source.match(/\\(?:[a-zA-Z]+|.)|[^\s]/gu) ?? [];
  let position = 0;
  function group(depth) {
    if (tokens[position++] !== '{') throw new Error('Expected a braced argument.');
    const body = sequence(depth + 1);
    if (tokens[position++] !== '}') throw new Error('Missing closing brace.');
    return body;
  }
  function atom(depth) {
    if (tokens[position] === '{') return group(depth);
    let token = tokens[position++];
    if (!token || /^[}\^_$%&#~]$/u.test(token)) throw new Error('Expected a math atom.');
    if (token === '\\frac') return tag('f', tag('num', group(depth)) + tag('den', group(depth)));
    if (token === '\\sqrt') return radical(group(depth));
    if (token.startsWith('\\')) {
      const name = token.slice(1);
      if (/^[{}_%&#$]$/u.test(name)) token = name;
      else if (Object.hasOwn(symbols, name)) token = symbols[name];
      else throw new Error('Unsupported LaTeX command: ' + token.slice(0, 40));
    }
    return tag('r', mathText(token));
  }
  function sequence(depth) {
    if (depth > 24) throw new Error('LaTeX nesting limit exceeded.');
    let body = '';
    while (position < tokens.length && tokens[position] !== '}') {
      const base = atom(depth);
      let sub = '', sup = '';
      while (tokens[position] === '_' || tokens[position] === '^') {
        const isSub = tokens[position++] === '_';
        if (isSub ? sub : sup) throw new Error('Duplicate script.');
        if (isSub) sub = tag('sub', atom(depth));
        else sup = tag('sup', atom(depth));
      }
      body += sub || sup ? tag(sub && sup ? 'sSubSup' : sub ? 'sSub' : 'sSup', tag('e', base) + sub + sup) : base;
    }
    if (!body) throw new Error('Expected a nonempty expression.');
    return body;
  }
  const body = sequence(0);
  if (position !== tokens.length) throw new Error('Unexpected closing brace.');
  return tag('oMath', body);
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
const math = ({ latex, omml }) => latex === undefined ? ommlMath(omml) : latexMath(latex);
export const equationArgs = z.strictObject({
  latex: id.max(2048).optional().describe('Math only: symbols, scripts, braced fractions and square roots. No delimiters.'),
  omml: id.max(65536).optional().describe('One m:oMath: runs, fractions, scripts or radicals; no Word content.'),
  number: z.string().regex(/^\d{1,8}(?:[-.]\d{1,8}){0,3}$/u).optional().describe('Static label, e.g. 1-1 becomes （1-1）.'),
  alignment: z.enum(['left', 'center', 'right']).optional().describe('Paragraph only. Default: center.'),
  target: z.strictObject({ kind: z.literal('block'), nodeType: z.enum(['paragraph', 'heading', 'listItem', 'table']), nodeId: id }).optional(),
  placement: z.enum(['before', 'after']).optional(),
  inline: z.strictObject({ blockId: id, offset: z.int().nonnegative() }).optional().describe('Collapsed text position in a body block.'),
}).superRefine((args, ctx) => {
  const { latex, omml, target, placement, inline, alignment, number } = args;
  if ((latex === undefined) === (omml === undefined))
    return ctx.addIssue({ code: 'custom', message: 'Supply exactly one of latex or omml.' });
  if (inline && (target || placement || alignment || number))
    return ctx.addIssue({ code: 'custom', message: 'Inline math cannot have paragraph settings or a number.' });
  if (placement && !target) return ctx.addIssue({ code: 'custom', message: 'Placement requires a block target.' });
  if (latex?.length > 2048 || omml?.length > 65536) return;
  try {
    math(args);
  } catch (error) {
    ctx.addIssue({ code: 'custom', path: [latex === undefined ? 'omml' : 'latex'], message: error.message });
  }
});

export async function insertEquation(doc, { expectedRevision, ...input }) {
  const args = equationArgs.parse(input);
  const { inline, target, placement = 'after', number, alignment = 'center' } = args;
  const value = math(args);
  const insert = (position, revision) => {
    const point = { kind: 'text', ...position };
    return doc.insert({ type: 'ooxml', namespaces, value, expectedRevision: revision,
      target: { kind: 'selection', start: point, end: point } });
  };
  if (inline) return insert(inline, expectedRevision);

  // 共享文档只接受单段选区中的完整公式。段落和编号由 SDK 创建，不拼接到数学 XML 中。
  const created = await doc.create.paragraph({ expectedRevision,
    ...(target && { at: { kind: placement, target } }), ...(number && { text: '（' + number + '）' }) });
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
    return await insert({ blockId: created.paragraph.nodeId, offset: 0 }, current);
  } catch (error) {
    throw Object.assign(error, { details: { ...error.details, partialEquation: partial } });
  }
}
