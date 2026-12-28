import { execFile } from 'node:child_process';
import { existsSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import temml from 'temml';
import { mml2omml } from 'mathml2omml';
import { SaxesParser } from 'saxes';

export function mathML(source, displayMode) {
  let depth = 0;
  for (const [part] of source.matchAll(/\\.|[{}]/gu)) {
    if (part === '{' && ++depth > 24) throw new Error('LaTeX nesting limit exceeded.');
    if (part === '}') depth--;
  }
  if (/[\u0000-\u0008\u000B\u000C\u000E-\u001F\p{Cs}\uFFFE\uFFFF]/u.test(source))
    throw new Error('Invalid math text.');
  let xml;
  try {
    xml = temml.renderToString(source, {
      xml: true, displayMode, throwOnError: true, trust: false, maxExpand: 500, maxSize: [100, 100],
    });
  } catch (error) {
    throw new Error('Expected a nonempty expression. ' + error.message);
  }
  if (xml.length > 256 * 1024 || !xml.replace(/<[^>]*>/gu, '').trim() || /<merror\b/u.test(xml))
    throw new Error('Expected a nonempty expression within the MathML size limit.');
  return xml;
}

const officeXsl = process.platform === 'win32' && [process.env.ProgramFiles, process.env['ProgramFiles(x86)']]
  .filter(Boolean).flatMap((root) => ['root/Office16', 'Office16'].map((sub) =>
    join(root, 'Microsoft Office', sub, 'MML2OMML.XSL'))).find(existsSync);

async function transformOffice(items) {
  const script = fileURLToPath(new URL('../scripts/mathml-to-omml.ps1', import.meta.url));
  return new Promise((resolve, reject) => {
    const child = execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-File', script, officeXsl],
      { windowsHide: true, timeout: 45000, maxBuffer: 32 * 1024 * 1024 }, (error, stdout) => {
        if (error) return reject(error);
        try {
          resolve(stdout.trim().split(/\r?\n/u).map((line) => JSON.parse(line)));
        } catch (err) { reject(err); }
      });
    child.stdin.on('error', reject);
    child.stdin.end(JSON.stringify(items));
  });
}

export const mathKey = ({ latex, inline }) => (inline ? 'inline:' : 'display:') + latex;

// Share the stylesheet compilation across one edit. Never retain another document's expressions.
export async function convertMath(expressions, engine = officeXsl ? 'office' : 'js') {
  const unique = new Map(expressions.filter((e) => e.latex !== undefined).map((e) => [mathKey(e), e]));
  const converted = new Map();
  const keys = [...unique.keys()];
  for (let start = 0; start < keys.length; start += 256) {
    const batch = keys.slice(start, start + 256);
    const items = batch.map((key) => {
      const { latex, inline } = unique.get(key);
      return mathML(latex, !inline);
    });
    const output = engine === 'office' ? await transformOffice(items) : items.map((xml) => mml2omml(xml, { disableDecode: true }));
    if (output.length !== items.length) throw new Error('Incomplete MathML conversion.');
    for (const [i, value] of output.entries()) {
      let mathText = '';
      const parser = new SaxesParser({ xmlns: true });
      parser.on('opentag', ({ uri }) => {
        if (uri !== 'http://schemas.openxmlformats.org/officeDocument/2006/math' &&
            uri !== 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
          throw new Error('Unexpected namespace in converted math.');
      });
      parser.on('text', (text) => { mathText += text; });
      parser.write(value).close();
      if (!/^<m:oMath\b/u.test(value) || !mathText.trim()) throw new Error('Empty or invalid converted math.');
      converted.set(batch[i], value);
    }
  }
  return converted;
}
