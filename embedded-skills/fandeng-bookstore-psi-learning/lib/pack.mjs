import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, renameSync, rmSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { attribution, command, ensure, git, label, line, read, safe, save, within, write } from './io.mjs';
import { discoveryRoots, readDiscoveryRoots } from './discovery.mjs';

export const core = [
  'asc.mjs', 'GUIDE.md', 'repair/SKILL.md', 'lib/io.mjs', 'lib/hosts.mjs', 'lib/discovery.mjs',
  'lib/task.mjs', 'lib/rules.mjs', 'lib/env.mjs', 'lib/pack.mjs', 'lib/knowledge.mjs'
];
export const required = ['skill.json', 'adapter.mjs', 'guide.md', 'okf/index.md'];
const configFiles = ['package.json', 'package-lock.json'];

function copy(root, target, names) {
  for (const name of names) write(safe(target, name), readFileSync(safe(root, name)));
}

export function inspectDomain(src) {
  const skill = read(safe(src, 'skill.json'));
  label(skill.name);
  line(skill.description);
  ensure(Array.isArray(skill.files), 'skill.files must be an explicit file list');
  ensure(Boolean(existsSync(join(src, 'environment.json'))) === skill.files.includes('environment.json'),
    'List environment.json in skill.files');
  const names = [...required, ...skill.files];
  for (const name of names) {
    ensure(typeof name === 'string' && /^[a-zA-Z0-9_-][a-zA-Z0-9_./-]*$/.test(name)
      && name.split('/').every(p => p && !p.startsWith('.') && !/^(node_modules|private|work|runtime)$/i.test(p)),
      'Invalid package path: ' + name);
  }
  if (existsSync(join(src, 'package.json'))) names.push(...configFiles);
  ensure(new Set(names.map(n => n.toLowerCase())).size === names.length, 'Duplicate file');
  for (const name of names) {
    const file = safe(src, name);
    ensure(existsSync(file), 'Missing package input: ' + name);
    if (!name.startsWith('okf/') || !name.endsWith('.md')) continue;
    const header = readFileSync(file, 'utf8').replaceAll('\r\n', '\n').match(/^---\n([\s\S]*?)\n---\n/);
    ensure(header, 'Missing OKF frontmatter: ' + name);
    const meta = JSON.parse(header[1]);
    if (name === 'okf/index.md') ensure(meta.okf_version === '0.3', 'Expected OKF 0.3');
    else if (!/\/(index|log)\.md$/.test(name)) line(meta.type);
  }
  return { skill, names };
}

export function generate(kind, base, input, opts) {
  const message = attribution(opts.harness, opts.model);
  const destination = resolve(line(opts.out));
  const roots = discoveryRoots(destination, readDiscoveryRoots(opts['discovery-roots']));
  ensure(kind === 'hub' || !roots.some(root => within(root, destination)),
    'Build the suite outside Skill discovery roots and use bind for distribution');
  ensure(!existsSync(destination), 'Destination exists: ' + destination);
  mkdirSync(dirname(destination), { recursive: true });
  const parent = realpathSync(dirname(destination));
  const stage = mkdtempSync(join(parent, '.asc-build-'));
  try {
    let name;
    if (kind === 'hub') {
      name = 'asc-hub';
      copy(join(base, 'hub'), stage, ['heartbeat.mjs', 'README.md']);
      copy(join(base, 'cell/lib'), stage, ['io.mjs']);
      save(join(stage, 'registry.json'), { suites: [] });
    } else {
      const src = realpathSync(input);
      const { skill, names } = inspectDomain(src);
      name = skill.name;
      const template = join(base, 'cell');
      copy(template, stage, core);
      copy(src, join(stage, 'domain'), names);
      if (kind === 'creator') {
        copy(template, join(stage, 'cell'), core);
        const sample = join(base, 'examples/text-report');
        copy(sample, join(stage, 'example'), inspectDomain(sample).names);
      }
      save(join(stage, 'rules.json'), { schema: 1, events: [] });
      save(join(stage, 'package.json'), {
        name, private: true, type: 'module', engines: { node: '>=24' },
        scripts: { audit: 'node asc.mjs audit', pulse: 'node asc.mjs pulse' }
      });
      write(join(stage, 'SKILL.md'), stub(skill, './GUIDE.md'));
    }
    // Domain files can carry byte-level receipts from an existing installation.
    write(join(stage, '.gitattributes'), '* text=auto eol=lf\ndomain/** -text\n');
    write(join(stage, '.gitignore'), '.local/\nnode_modules/\n.env*\n*.log\n');
    git(stage, 'init', '-b', 'main');
    git(stage, 'add', '--all');
    git(stage, 'commit', '-m', 'Initialize ' + name + ' from ASC 2\n\n' + message);
    if (kind !== 'hub') {
      command(stage, process.execPath, ['asc.mjs', 'pulse']);
      command(stage, process.execPath, ['asc.mjs', 'audit']);
    } else {
      command(stage, process.execPath, ['heartbeat.mjs', 'status']);
    }
    ensure(!git(stage, 'status', '--porcelain'), 'Generation modified tracked files');
    const head = git(stage, 'rev-parse', 'HEAD');
    for (const name of git(stage, 'ls-files', '--others', '--ignored', '--exclude-standard', '--', 'domain').split('\n')) {
      ensure(!name, 'Ignored domain input: ' + name);
    }
    ensure(!existsSync(destination), 'Destination in use');
    renameSync(stage, join(parent, basename(destination)));
    return { name, destination, head };
  } finally {
    rmSync(stage, { recursive: true, force: true, maxRetries: 3 });
  }
}

export function stub(skill, guide) {
  return ['---', 'name: ' + label(skill.name), 'description: ' + JSON.stringify(line(skill.description)), '---',
    '', 'Read ' + JSON.stringify(guide) + ' and follow the task-specific instructions from the user project.', ''].join('\n');
}
