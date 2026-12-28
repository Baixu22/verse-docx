import { z } from 'zod';
import { ruleArgs, ruleIndex } from './acceptance-contracts.mjs';
import { fail, page, views } from './contracts.mjs';
import { equationArgs, insertEquation } from './equation.mjs';
import { composeArgs, cellArgs, formattedCreate } from './compose-contracts.mjs';
import { compose, setCellContent } from './compose.mjs';
import { tocArgs, insertToc } from './thesis-plan.mjs';

// File and session ownership stays with the host. Revision is captured on the bound handle.
const reserved = new Set(['doc', 'out', 'force', 'sessionId', 'expectedRevision', 'valueFile', 'dryRun']);
const own = (obj, key) => obj != null && Object.hasOwn(obj, key);

// The SDK uses "json" for unknown values, including union branches. In JSON
// Schema an unconstrained branch must not make its typed siblings mutually exclusive.
function jsonSchema(schema) {
  if (Array.isArray(schema)) return schema.map(jsonSchema);
  if (!schema || typeof schema !== 'object') return schema;
  if (schema.type === 'json') {
    const { type, ...rest } = schema;
    return { ...rest, 'x-sdk-type': type };
  }
  const entries = Object.entries(schema).map(([key, value]) => [
    key === 'oneOf' && value.some?.((branch) => branch.type === 'json') ? 'anyOf' : key, jsonSchema(value),
  ]);
  return Object.fromEntries(entries);
}

export async function createCatalog(client, doc) {
  const { operations } = await client.describe();
  const caps = await doc.capabilities.get({});
  const entries = new Map();
  for (const [name, [description, schema]] of Object.entries(views)) {
    entries.set(name, { name, description, mode: 'read', schema });
  }
  for (const { id, description, mutates } of operations) {
    if (!id.startsWith('doc.')) continue;
    const name = id.slice(4);
    if (entries.has(name) || !own(caps.operations, name)) continue;
    const cap = caps.operations[name];
    if (!cap.available) continue;
    const parts = name.split('.');
    const method = parts.pop();
    let parent = doc;
    for (const key of parts) parent = own(parent, key) ? parent[key] : undefined;
    if (typeof parent?.[method] !== 'function') continue;
    entries.set(name, {
      name,
      description,
      id,
      mode: mutates ? 'write' : 'read',
      tracked: mutates ? cap.trackedSupport : undefined,
      invoke: parent[method].bind(parent),
    });
  }

  if (entries.get('insert')?.mode === 'write') {
    entries.set('verse.insertEquation', {
      name: 'verse.insertEquation', mode: 'write', schema: equationArgs,
      description: 'Insert editable Word math from Temml-supported LaTeX or restricted OMML. Use inline or a centered paragraph. Only target may be bound to an earlier block receipt.',
      invoke: (args, converted) => insertEquation(doc, args, converted),
    });
  }
  if (entries.has('replace') && entries.has('create.paragraph')) {
    entries.set('verse.compose', {
      name: 'verse.compose', mode: 'write', schema: composeArgs,
      description: 'Insert ordered paragraphs, headings, equations and rectangular tables with rich runs as one edit step.',
      invoke: (args, converted) => compose(doc, args, converted),
    });
  }
  if (entries.has('selection.extractOoxml') && entries.has('blocks.delete') && entries.has('replace')) {
    entries.set('tables.setCellContent', {
      name: 'tables.setCellContent', mode: 'write', schema: cellArgs,
      description: 'Replace a cell in a simple rectangular body table. Use the returned table address for subsequent writes. Use batch composition to build entire tables.',
      invoke: (args, converted) => setCellContent(doc, args, converted),
    });
  }

  entries.set('verse.insertToc', {
    name: 'verse.insertToc', mode: 'write', schema: tocArgs,
    description: '在指定标题前插入 Word 目录域。导出后用 toc.update 重建简单域的页码链接，再精确复查。',
    invoke: (args) => insertToc(doc, args),
  });

  function lookup(name, mode) {
    const op = entries.get(name);
    if (!op) fail('UNKNOWN_OPERATION', 'Use catalog to find an available operation: ' + name);
    if (mode && mode !== op.mode) fail('WRONG_MODE', name + ' requires ' + op.mode + ' mode.');
    return op;
  }

  async function parameters(op) {
    if (!op.params) {
      const { operation } = await client.describeCommand({ operationId: op.id });
      if (operation.id !== op.id) fail('INVALID_CONTRACT', op.name);
      op.params = operation.params.filter((p) => !reserved.has(p.name));
    }
    return op.params;
  }

  async function describe(input) {
    const { op: name, param, mode, search } = input;
    if (name) {
      const op = lookup(name, mode);
      const result = { op: name, mode: op.mode, description: op.description, tracked: op.tracked };
      if (op.schema) {
        if (name === 'verse.acceptance' && param?.startsWith('rules.')) {
          const kind = param.slice('rules.'.length);
          if (!own(ruleArgs, kind)) fail('UNKNOWN_PARAMETER', param);
          return { ...result, kind, parameters: z.toJSONSchema(ruleArgs[kind], { io: 'input' }) };
        }
        const schema = name === 'verse.acceptance' ? op.schema.extend({ rules: ruleIndex })
          : name === 'verse.submissionCheck' ? op.schema.extend({
            sources: z.array(op.schema.shape.sources.element.extend({ rules: ruleIndex })).min(1),
          }) : op.schema;
        const { properties, required } = z.toJSONSchema(schema, { io: 'input' });
        if (param && !own(properties, param)) fail('UNKNOWN_PARAMETER', param);
        return { ...result, parameters: param ? properties[param] : properties, required };
      }
      const params = await parameters(op);
      if (Object.hasOwn(formattedCreate, name)) {
        result.withFormatProfile = z.toJSONSchema(formattedCreate[name], { io: 'input' });
        if (param === 'formatProfile') return { ...result, parameters: result.withFormatProfile.properties.formatProfile };
      }
      if (param) {
        const detail = params.find((p) => p.name === param);
        if (!detail) fail('UNKNOWN_PARAMETER', param);
        return { ...result, parameter: { ...detail, ...(detail.schema && { schema: jsonSchema(detail.schema) }) } };
      }
      const properties = Object.fromEntries(params.map((p) => [p.name, {
        ...(p.description && { description: p.description }),
        ...(p.schema ? jsonSchema(p.schema) : ['number', 'boolean', 'string', 'integer'].includes(p.type) ? { type: p.type } : {}),
      }]));
      return { ...result, parameters: { type: 'object', properties, additionalProperties: false,
        required: params.filter((p) => p.required).map((p) => p.name) } };
    }
    if (param) fail('MISSING_OPERATION', 'Specify op with param.');
    const matches = [...entries.values()].filter((op) => !mode || mode === op.mode);
    if (!search) {
      const groups = {};
      for (const { name, mode } of matches) {
        const group = name.includes('.') ? name.split('.')[0] : 'document';
        groups[group] ??= { read: 0, write: 0 };
        groups[group][mode]++;
      }
      const operations = { read: [], write: [] };
      for (const op of matches) operations[op.mode].push(op.name);
      return { total: matches.length, groups, operations };
    }
    const terms = search.toLowerCase().split(/\s+/);
    const hit = matches.filter((op) =>
      terms.every((term) =>
        (op.name + ' ' + op.description + (op.name.includes('.') ? '' : ' document')).toLowerCase().includes(term),
      ),
    );
    hit.sort(
      (a, b) => Number(b.name.toLowerCase().startsWith(terms[0])) - Number(a.name.toLowerCase().startsWith(terms[0])),
    );
    return page(
      hit.map(({ name, mode, description, tracked }) => ({
        op: name,
        mode,
        description,
        tracked,
      })),
      input,
    );
  }

  async function validate(op, args) {
    if (op.schema) return op.schema.parse(args);
    const params = await parameters(op);
    for (const key of Object.keys(args)) {
      if (!params.some((p) => p.name === key))
        fail('UNKNOWN_PARAMETER', op.name + '.' + key + ' is not a bound parameter.');
    }
    for (const { name, required } of params) {
      if (required && !own(args, name)) fail('MISSING_PARAMETER', op.name + ' requires ' + name);
    }
    if (op.name === 'templates.apply' && args.source?.kind !== 'base64')
      fail('INLINE_ONLY', 'Use {kind:"base64", data, filename}. Only the local CLI reads absolute DOCX paths.');
    if (['images.replaceSource', 'create.image'].includes(op.name) && !/^data:image\//i.test(args.src)) {
      fail('INLINE_ONLY', 'Use a data:image URI. Only the local CLI reads absolute image paths.');
    }
    return args;
  }
  return { describe, lookup, validate };
}
