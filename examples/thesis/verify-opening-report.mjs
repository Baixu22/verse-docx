import { readFile, writeFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { runFile } from '../../apps/docx-agent/src/index.mjs';

const [input, rulesFile = 'examples/thesis/opening-report.exact.acceptance.json', output] = process.argv.slice(2);
if (!input) throw new Error('Usage: node examples/thesis/verify-opening-report.mjs <input.docx> [rules.json] [output.json]');

const file = resolve(input);
const rules = JSON.parse(await readFile(resolve(rulesFile), 'utf8'));
const response = await runFile(file, 'read', { op: 'verse.acceptance', args: rules });
const report = {
  file,
  version: response.version,
  acceptance: response.result,
};
const json = JSON.stringify(report, null, 2);
if (output) await writeFile(resolve(output), `${json}\n`, 'utf8');
console.log(json);
if (!response.result.ok) process.exitCode = 2;
