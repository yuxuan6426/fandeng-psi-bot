import { existsSync, mkdirSync, readFileSync, realpathSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { digest, ensure, label, line, read, safe, save, within, write } from './io.mjs';
import { assertUniqueEntry, discoveryRoots } from './discovery.mjs';
import { stub } from './pack.mjs';

export function bindings(root, skill, { host, discovery = [], repair = false } = {}) {
  const config = safe(root, '.local/hosts.json');
  const hosts = existsSync(config) ? read(config) : [];
  const entries = hosts.map(item => typeof item === 'string' ? { folder: item, roots: [] } : item);
  const name = label(skill.name);
  let pending;
  if (host) {
    const target = resolve(line(host));
    const folder = existsSync(target) ? realpathSync(target) : target;
    ensure(!discovery.length || discovery.some(scope => within(scope, folder)),
      'Discovery roots must include the destination: ' + folder);
    const existing = entries.find(item => item.folder === folder);
    if (!existing) {
      const file = safe(folder, name, 'SKILL.md');
      ensure(!existsSync(file), 'Existing unmanaged host entry: ' + file);
      pending = { folder, roots: discovery };
      entries.push(pending);
    } else if (discovery.length) {
      existing.roots = discovery;
      pending = existing;
    }
  }
  const planned = entries.map(({ folder }) => safe(folder, name, 'SKILL.md'));
  for (const [index, { folder, roots }] of entries.entries()) {
    assertUniqueEntry(name, planned[index], discoveryRoots(folder, roots.length ? roots : [folder]), planned);
  }
  const marker = '<!-- asc-owner: ' + digest(root) + ' -->';
  const content = stub(skill, join(root, 'GUIDE.md')) + marker + '\n';
  const results = entries.map(({ folder }, index) => {
    if (folder === pending?.folder) mkdirSync(folder, { recursive: true });
    ensure(realpathSync(folder) === folder, 'Host path moved: ' + folder);
    const file = planned[index];
    const old = existsSync(file) ? readFileSync(file, 'utf8') : null;
    if (old === content) return { file, status: 'ok' };
    ensure(repair && (old === null || old.trimEnd().endsWith(marker)), 'Inspect changed host entry: ' + file);
    return { file, status: 'pending' };
  });
  if (pending) save(config, entries.map(item => item.roots.length ? item : item.folder));
  return results.map(result => {
    if (result.status === 'ok') return result;
    write(result.file, content);
    return { file: result.file, status: 'repaired' };
  });
}
