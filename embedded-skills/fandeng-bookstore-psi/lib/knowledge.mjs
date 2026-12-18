import { existsSync, readFileSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { attribution, ensure, git, json, label, line, read, safe, save, write } from './io.mjs';
import { inspectDomain } from './pack.mjs';

// Save intent before the first write. On restart, finish only matching edits.
const pending = '.local/learning.json';

function documents(root, note) {
  const { id, title, problem, method, evidence, harness, model } = note;
  label(id);
  ensure(!['log', 'index'].includes(id), 'Reserved OKF topic');
  for (const value of [title, problem, method, evidence]) line(value, 4096);
  ensure(!/[\[\]]/.test(title), 'Expected plain title');
  const trailers = attribution(harness, model);
  const topic = 'okf/' + id + '.md';
  const domain = join(root, 'domain');
  ensure(!existsSync(safe(domain, topic)), 'Topic exists: ' + topic);
  const manifest = read(join(domain, 'skill.json'));
  const index = readFileSync(join(domain, 'okf/index.md'), 'utf8').trimEnd();
  const meta = { type: 'method', title, description: problem };
  const text = ['---', JSON.stringify(meta), '---', '', '# ' + title, '', problem,
    '', '## 方法', '', method, '', '## 核验', '', evidence, ''].join('\n');
  manifest.files.push(topic);
  const files = {
    ['domain/' + topic]: text,
    'domain/skill.json': json(manifest),
    'domain/okf/index.md': index + '\n\n- [' + title + '](' + id + '.md)\n'
  };
  return { files, message: 'Record OKF method ' + id + '\n\n' + trailers, source: topic };
}

export function learn(root, note) {
  const record = safe(root, pending);
  const head = git(root, 'rev-parse', 'HEAD');
  if (!existsSync(record)) {
    ensure(!git(root, 'status', '--porcelain'), 'Commit local edits before recording experience');
    save(record, { head, note, ...documents(root, note) });
  }
  const tx = read(record);
  ensure(json(tx.note) === json(note), 'Retry with the original pending OKF document');
  const paths = Object.keys(tx.files);
  ensure(paths.length === 3 && paths[0] === 'domain/' + tx.source && /^okf\/[a-z0-9-]+\.md$/.test(tx.source)
    && paths[1] === 'domain/skill.json' && paths[2] === 'domain/okf/index.md', 'Invalid OKF intent');
  if (head === tx.head) {
    for (const [name, content] of Object.entries(tx.files)) {
      const file = safe(root, name);
      if (existsSync(file)) {
        const old = readFileSync(file, 'utf8');
        if (old === content) continue;
        ensure(name !== paths[0] && old.trimEnd() === git(root, 'show', head + ':' + name),
          'Concurrent OKF edit: ' + name);
      }
      write(file, content);
    }
    inspectDomain(join(root, 'domain'));
    git(root, 'add', '--intent-to-add', '--', paths[0]);
    git(root, 'commit', '--only', '-m', tx.message, '--', ...paths);
  }
  const commit = git(root, 'rev-parse', 'HEAD');
  ensure(git(root, 'rev-parse', commit + '^') === tx.head, 'Inspect OKF commit');
  for (const name of paths) {
    ensure(git(root, 'show', commit + ':' + name) === tx.files[name].trimEnd(), 'OKF commit differs: ' + name);
  }
  rmSync(record);
  return { source: tx.source, commit };
}
