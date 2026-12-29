import { attr, children, textOf } from './package-evidence.mjs';

export function fieldTarget(instruction) {
  const match = /^\s*(?:REF|PAGEREF|NOTEREF)\s+(?:"([^"]+)"|([^\s\\"]+))/iu.exec(instruction ?? '');
  return match?.[1] ?? match?.[2];
}

// Follow the field stack across paragraph boundaries. Keep instruction runs for
// renaming targets even when the bookmark name is split across several runs.
export function scanFields(root) {
  const fields = [], stack = [], paragraphs = [], bookmarks = [];
  let balanced = true, position = 0;
  function begin(node, paragraph, code) {
    const field = { node, paragraph, start: position, instructions: [], code: code ?? '',
      result: '', rows: new Map(), inResult: code !== undefined, simple: code !== undefined };
    fields.push(field);
    stack.push(field);
    return field;
  }
  function finish(field) {
    if (!field || stack.at(-1) !== field) { balanced = false; return; }
    field.end = position + 1;
    stack.pop();
  }
  function visit(node, paragraph) {
    position++;
    if (node.name === 'w:del' || node.name === 'w:moveFrom') return;
    if (node.name === 'w:p') {
      paragraph = { node, text: '', paragraphIndex: paragraphs.length + 1, start: position };
      paragraphs.push(paragraph);
    }
    const current = stack.at(-1);
    let simple;
    if (node.name === 'w:fldSimple') simple = begin(node, paragraph, attr(node, 'instr') ?? '');
    if (node.name === 'w:fldChar') {
      const kind = attr(node, 'fldCharType');
      if (kind === 'begin') begin(node, paragraph);
      else if (kind === 'separate' && current && !current.inResult) current.inResult = true;
      else if (kind === 'end' && !current?.simple) finish(current);
      else balanced = false;
    }
    if (node.name === 'w:instrText' && current && !current.inResult) {
      current.instructions.push(node);
      current.code += textOf(node);
    }
    if (node.name === 'w:bookmarkStart') bookmarks.push({ node, paragraph, start: position,
      offset: paragraph?.text.length, name: attr(node, 'name') });
    const link = node.name === 'w:hyperlink' && attr(node, 'anchor');
    const text = node.name === 'w:t' ? textOf(node) : node.name === 'w:tab' && !attr(node, 'val') ? '\t' : '';
    if (text && paragraph && stack.every((f) => f.inResult)) paragraph.text += text;
    if (text || link) for (const field of stack) {
      if (!field.inResult || !paragraph) continue;
      if (!field.rows.has(paragraph)) field.rows.set(paragraph, { text: '', targets: new Set() });
      const row = field.rows.get(paragraph);
      if (link) row.targets.add(link);
      row.text += text;
      field.result += text;
      if (current !== field && current.inResult) {
        const target = fieldTarget(current.code);
        if (target) row.targets.add(target);
      }
    }
    for (const child of children(node)) visit(child, paragraph);
    if (simple) finish(simple);
    if (node.name === 'w:p' && paragraph) paragraph.end = position + 1;
  }
  visit(root);
  for (const field of fields) {
    field.fieldType = field.code.trim().match(/^\w+/u)?.[0]?.toUpperCase();
    field.target = fieldTarget(field.code);
  }
  return { fields, paragraphs, bookmarks, balanced: balanced && !stack.length };
}
