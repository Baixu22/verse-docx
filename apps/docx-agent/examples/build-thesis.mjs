import { readFile } from 'node:fs/promises';
import { runFile } from '../src/index.mjs';

const load = async (name) => JSON.parse(await readFile(new URL(name, import.meta.url), 'utf8'));
const { version, result: plan } = await runFile(null, 'read', await load('thesis-plan.json'));
const { before, steps, after, savedAfter } = plan;
const request = { version, before, steps, after: [...after, ...savedAfter] };
const output = process.argv[2];
if (output) {
  const profile = await load('submission.json');
  request.output = output;
  request.finalize = { tocPageNumbers: true };
  request.after.push({ ...profile, path: 'automatedOk', expect: true });
}
const receipt = await runFile(null, 'edit', request);
const checked = output && await runFile(output, 'read', await load('submission.json'));
if (checked && checked.version !== receipt.version) throw new Error('终检时文件已变化，请重新读取。');
console.log(JSON.stringify({ status: receipt.status, version: receipt.version, checks: receipt.checks,
  finalization: receipt.finalization, submission: checked?.result }, null, 2));
