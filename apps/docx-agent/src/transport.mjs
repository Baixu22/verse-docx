import { basename, dirname, join, resolve } from 'node:path';
import { lstat } from 'node:fs/promises';
import { z } from 'zod';
import { fail, problem, tools } from './contracts.mjs';
import { runFile } from './files.mjs';

export function specifications(server = false) {
  return Object.entries(tools).map(([name, [description, input]]) => {
    const schema = server
      ? input.extend({
          from: z
            .string()
            .optional()
            .describe('A filename produced in this server session. Defaults to initial source.'),
        })
      : input;
    const inputSchema = z.toJSONSchema(schema, { io: 'input', target: 'draft-7' });
    return { name: server ? 'docx_' + name : name, description, inputSchema };
  });
}

// Keep ordinary responses small. Oversized payloads are never truncated before verification.
export function encode(value, budget = 8000) {
  const json = JSON.stringify(value);
  if (json.length <= budget) return json;
  const data = value.result ?? value;
  const summary = {
    version: value.version,
    status: value.status,
    ok: data.ok,
    code: value.code,
    message: value.message,
    output: value.output,
    passed: data.passed,
    failed: data.failed,
    unknown: data.unknown,
    truncated: true,
    characters: json.length,
    keys: typeof data === 'object' && data !== null ? Object.keys(data).slice(0, 25) : undefined,
    hint: 'Use path, pick, limit or offset; for long read values use chunk:{offset:0,version}, then echo digest at nextOffset. For an exact parameter schema, use catalog with op and param.',
    preview: json.slice(0, Math.floor(budget / 3)),
  };
  return JSON.stringify(summary);
}

export async function serve(file) {
  const { Server } = await import('@modelcontextprotocol/sdk/server/index.js');
  const { StdioServerTransport } = await import('@modelcontextprotocol/sdk/server/stdio.js');
  const { CallToolRequestSchema, ListToolsRequestSchema } = await import('@modelcontextprotocol/sdk/types.js');
  const server = new Server(
    { name: 'verse-docx', version: '0.1.0' },
    {
      capabilities: { tools: {} },
      instructions:
        'Read verse.overview, then locate exact anchors with verse.find. Get op details before writing. Use the file version for edit. Omit output for a preview. Supply after checks. Save to a new filename. Pass from to work on a saved result.',
    },
  );
  const generated = new Set();
  const directory = file ? dirname(resolve(file)) : process.cwd();
  server.setRequestHandler(ListToolsRequestSchema, async () => ({ tools: specifications(true) }));
  async function call({ params }) {
    try {
      const { from, ...input } = params.arguments ?? {};
      if (from !== undefined && !generated.has(from))
        fail('UNKNOWN_SOURCE', 'Use the original or a result of this session.');
      const source = from ? join(directory, from) : file;
      if (from && !(await lstat(source)).isFile()) fail('INVALID_PATH', 'Expected a regular document.');
      if (!params.name.startsWith('docx_')) fail('UNKNOWN_TOOL', params.name);
      const name = params.name.slice(5);
      const { output } = input;
      if (output !== undefined) {
        if (typeof output !== 'string' || basename(output) !== output || /[\\/:]/.test(output)) {
          fail('INVALID_PATH', 'Use a filename in the source directory.');
        }
        input.output = join(directory, output);
      }
      const result = await runFile(source, name, input);
      if (result.status === 'saved') generated.add(result.output);
      return { content: [{ type: 'text', text: encode(result) }] };
    } catch (error) {
      return { isError: true, content: [{ type: 'text', text: encode(problem(error)) }] };
    }
  }
  // A stdio connection owns a single ordered stream of versions and file publications.
  let pending = Promise.resolve();
  server.setRequestHandler(CallToolRequestSchema, (request) => {
    pending = pending.then(() => call(request));
    return pending;
  });
  await server.connect(new StdioServerTransport());
}
