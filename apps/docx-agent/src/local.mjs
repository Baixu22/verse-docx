import { readFile, writeFile } from 'node:fs/promises';
import { basename, extname, isAbsolute } from 'node:path';
import { profileToRules } from './style-profile.mjs';
import { blankTemplate } from './template.mjs';
import { runFile } from './files.mjs';
import { views } from './contracts.mjs';

function localPath(path, extensions) {
  if (typeof path !== 'string' || !isAbsolute(path) || !extensions.includes(extname(path).toLowerCase()))
    throw new Error('Use an absolute local path ending in ' + extensions.join(', '));
  return path;
}

const readJSON = async (path) => JSON.parse((await readFile(localPath(path, ['.json']), 'utf8')).replace(/^\uFEFF/u, ''));
const saveJSON = (path, value) => writeFile(localPath(path, ['.json']), JSON.stringify(value, null, 2), { flag: 'wx', mode: 0o600 });

async function inlineImage(args) {
  if (typeof args.src !== 'string' || !isAbsolute(args.src)) return;
  const path = localPath(args.src, ['.png', '.jpg', '.jpeg', '.gif']);
  const mime = extname(path).slice(1).toLowerCase().replace(/^jpg$/u, 'jpeg');
  args.src = 'data:image/' + mime + ';base64,' + await readFile(path, 'base64');
}

function applySample(block, profile) {
  if (typeof block.formatProfile !== 'string') return;
  const name = block.formatProfile;
  if (!profile?.samples || !Object.hasOwn(profile.samples, name)) throw new Error('Missing format sample ' + name);
  block.formatProfile = profile.samples[name].formatProfile;
}

async function prepareLocal(input, tool) {
  if (tool === 'edit') {
    const profile = input.profilePath && await readJSON(input.profilePath);
    delete input.profilePath;
    for (const { op, args } of input.steps ?? []) {
      if (!args) continue;
      if (op === 'blocks.copySection' && args.source?.path) {
        if (args.source.data) throw new Error('Supply source.path or source.data.');
        args.source.data = await readFile(localPath(args.source.path, ['.docx']), 'base64');
        delete args.source.path;
      }
      if (['create.paragraph', 'create.heading', 'create.table'].includes(op)) applySample(args, profile);
      if (op === 'verse.compose') for (const block of args.blocks ?? []) applySample(block, profile);
      if (op === 'create.image' || op === 'images.replaceSource') await inlineImage(args);
      if (op === 'templates.apply' && (typeof args.source === 'string' || args.source?.kind === 'path')) {
        const path = localPath(args.source.path ?? args.source, ['.docx']);
        args.source = { kind: 'base64', filename: basename(path), data: await readFile(path, 'base64') };
      }
    }
  }
  if (tool === 'read' && input.op === 'verse.thesisPlan' && input.args) {
    const args = input.args;
    const profile = args.profilePath && await readJSON(args.profilePath);
    delete args.profilePath;
    for (const section of [...(args.sections ?? []), ...(args.backMatter ?? [])]) {
      applySample(section, profile);
      for (const block of section.blocks ?? []) {
        applySample(block, profile);
        if (block.kind === 'figure') await inlineImage(block);
      }
    }
  }
  const checks = tool === 'read' ? [input] : [...(input.checks ?? []), ...(input.before ?? []), ...(input.after ?? [])];
  for (const { op, args } of checks) {
    if (['verse.acceptance', 'verse.render', 'verse.toc', 'verse.captions', 'verse.media', 'verse.crossReferences', 'verse.submissionCheck'].includes(op) && args?.pdf?.path) {
      if (args.pdf.data) throw new Error('Supply pdf.path or pdf.data.');
      args.pdf.data = await readFile(localPath(args.pdf.path, ['.pdf']), 'base64');
      delete args.pdf.path;
    }
    if (op !== 'verse.acceptance' || !args?.rulesPath) continue;
    if (args.rules) throw new Error('Supply rules or rulesPath.');
    args.rules = (await readJSON(args.rulesPath)).rules;
    delete args.rulesPath;
  }
}

// Path expansion belongs exclusively to a local CLI invocation, never to MCP or bound sessions.
export async function runLocal(source, tool, input) {
  if (tool === 'read' && input.op === 'sections.splitDocument' && input.args?.output) {
    const { output, version, ...args } = input.args;
    if (input.path || input.pick || input.chunk) throw new Error('Export the complete section.');
    const response = await runFile(source, tool, { ...input, args });
    if (response.version !== version) throw Object.assign(new Error('Inspect the source version before splitting.'), { code: 'STALE_SOURCE' });
    const { data, ...result } = response.result;
    await writeFile(localPath(output, ['.docx']), Buffer.from(data, 'base64'), { flag: 'wx', mode: 0o600 });
    return { version, output, result };
  }
  if (tool === 'read' && input.op === 'verse.profileToRules' && input.args) {
    const { profilePath, rulesPath, ...args } = input.args;
    if (profilePath && args.profile) throw new Error('Supply profile or profilePath.');
    if (profilePath) args.profile = await readJSON(profilePath);
    input.args = args;
    if (profilePath || rulesPath) {
      if (Object.keys(input).some((key) => !['op', 'args'].includes(key))) throw new Error('Compile the complete profile.');
      const result = profileToRules(views[input.op][1].parse(args));
      if (rulesPath) await saveJSON(rulesPath, result);
      return { version: result.sourceSha256, result, rulesPath };
    }
  }
  if (tool === 'read' && input.op === 'verse.extractStyleProfile' && input.args) {
    const { profilePath, templatePath, ...args } = input.args;
    if (profilePath || templatePath) {
      if (input.path || input.pick || input.chunk) throw new Error('Export the complete profile.');
      const { version, result } = await runFile(source, tool, { ...input, args });
      const template = templatePath && blankTemplate(await readFile(source), version);
      if (profilePath) await saveJSON(profilePath, result);
      if (template) await writeFile(localPath(templatePath, ['.docx']), template, { flag: 'wx', mode: 0o600 });
      return { version, profilePath, templatePath, result: profilePath
        ? { samples: Object.keys(result.samples), sectionCount: result.sections.length } : result };
    }
  }
  await prepareLocal(input, tool);
  const response = await runFile(source, tool, input);
  if (tool === 'catalog' && input.op && !input.path) {
    const hint = {
      'create.image': 'src also accepts an absolute PNG, JPEG or GIF path.',
      'images.replaceSource': 'src also accepts an absolute PNG, JPEG or GIF path.',
      'templates.apply': 'source also accepts an absolute DOCX path.',
      'verse.thesisPlan': 'Figure src accepts an absolute path. Use args.profilePath with named formatProfile values.',
      'verse.compose': 'Use edit.profilePath with named block formatProfile values.',
      'verse.acceptance': 'Use args.rulesPath to load a compiled rules file.',
    }[input.op];
    if (hint) response.result.localCli = hint;
  }
  return response;
}
