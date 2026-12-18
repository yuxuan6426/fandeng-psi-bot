import { existsSync, readFileSync, readdirSync, realpathSync, statSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, isAbsolute, join, resolve } from 'node:path';
import { ensure, read, within } from './io.mjs';

const pathKey = path => process.platform === 'win32' ? path.toLowerCase() : path;

export function readDiscoveryRoots(file) {
  if (file === undefined) return [];
  const roots = read(resolve(file));
  ensure(Array.isArray(roots) && roots.length && roots.every(root =>
    typeof root === 'string' && isAbsolute(root)), 'Expected a JSON array of absolute Skill discovery roots');
  return roots.map(root => resolve(root));
}

export function discoveryRoots(folder, declared = []) {
  const user = homedir();
  const codexHome = process.env.CODEX_HOME || join(user, '.codex');
  const codex = [join(user, '.agents', 'skills'), resolve(codexHome, 'skills')];
  for (let project = process.cwd(); ; project = dirname(project)) {
    codex.push(join(project, '.agents', 'skills'));
    if (dirname(project) === project) break;
  }
  return codex.some(root => within(root, folder)) ? [...codex, ...declared] : declared;
}

function* skillFiles(folder, ancestors = new Set()) {
  if (!existsSync(folder) || !statSync(folder).isDirectory()) return;
  const real = pathKey(realpathSync(folder));
  if (ancestors.has(real)) return;
  const entry = join(folder, 'SKILL.md');
  if (existsSync(entry) && statSync(entry).isFile()) {
    yield entry;
    return;
  }
  const visited = new Set([...ancestors, real]);
  for (const item of readdirSync(folder, { withFileTypes: true })) {
    if (!item.name.startsWith('.') && (item.isDirectory() || item.isSymbolicLink())) {
      yield* skillFiles(join(folder, item.name), visited);
    }
  }
}

function skillName(file) {
  const header = readFileSync(file, 'utf8').match(/^\uFEFF?---[ \t]*\r?\n([\s\S]*?)\r?\n---[ \t]*(?:\r?\n|$)/);
  const match = header?.[1].match(/^name[ \t]*:[ \t]*(?:"([^"]+)"|'([^']+)'|([a-zA-Z0-9_-]+))[ \t]*(?:#.*)?\r?$/m);
  return match && (match[1] ?? match[2] ?? match[3]);
}

export function assertUniqueEntry(name, entry, roots, planned = []) {
  const destination = pathKey(resolve(entry));
  const distinctRoots = [...new Map(roots.map(root => [pathKey(resolve(root)), resolve(root)])).values()];
  const candidates = new Set(planned.filter(file => distinctRoots.some(root => within(root, file))));
  for (const root of distinctRoots) {
    for (const file of skillFiles(root)) {
      if (pathKey(file) !== destination && skillName(file) === name) candidates.add(file);
    }
  }
  const conflicts = [...candidates].filter(file => pathKey(file) !== destination);
  ensure(!conflicts.length,
    'Duplicate Skill "' + name + '" in one discovery scope: ' + [entry, ...conflicts].join(', '));
}
