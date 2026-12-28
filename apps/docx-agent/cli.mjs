import { readFile } from 'node:fs/promises';
import { createInterface } from 'node:readline';
import { withSession } from './src/files.mjs';
import { text } from 'node:stream/consumers';
import { problem } from './src/index.mjs';
import { runLocal } from './src/local.mjs';
import { encode, serve, specifications } from './src/transport.mjs';

const [tool, source, request, flag, ...extra] = process.argv.slice(2);
try {
  if (!tool || tool === '--help') {
    console.log(
      'docx <catalog|read|audit|edit> <path.docx|--new> [JSON|@plan.json|-] [--full]\ndocx session <path.docx|--new> [--full] (JSON lines: {tool,request})\ndocx mcp <path.docx|--new>\ndocx schema [tool]',
    );
  } else if (tool === 'schema') {
    console.log(JSON.stringify(specifications().filter((t) => !source || source === t.name)));
  } else {
    if (!source || (flag && flag !== '--full') || extra.length || (tool === 'mcp' && request))
      throw new Error('See docx --help');
    const path = source === '--new' ? null : source;
    if (tool === 'session') {
      if ((request && request !== '--full') || flag) throw new Error('See docx --help');
      await withSession(path, async (run) => {
        const lines = createInterface({ input: process.stdin, crlfDelay: Infinity });
        for await (const line of lines) {
          try {
            const { tool, request: payload = {} } = JSON.parse(line.replace(/^\uFEFF/u, ''));
            const result = await run(tool, payload);
            console.log(encode(result, request === '--full' ? Infinity : undefined));
          } catch (error) {
            console.log(encode(problem(error)));
          }
        }
      });
    } else if (tool === 'mcp') {
      await serve(path);
    } else {
      const raw =
        request === '-'
          ? await text(process.stdin)
          : request?.startsWith('@')
            ? await readFile(request.slice(1), 'utf8')
            : (request ?? '{}');
      const response = await runLocal(path, tool, JSON.parse(raw.replace(/^\uFEFF/, '')));
      console.log(encode(response, flag === '--full' ? Infinity : undefined));
      if (tool === 'audit' && !response.result.ok) process.exitCode = 2;
    }
  }
} catch (error) {
  console.error(encode(problem(error)));
  process.exitCode = 1;
}
