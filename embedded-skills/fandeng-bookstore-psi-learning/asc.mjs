import { existsSync, readdirSync, realpathSync, rmSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { ensure, exclusive, git, label, line, parse, read, repo, safe, save, within } from './lib/io.mjs';
import { environment } from './lib/env.mjs';
import { bindings } from './lib/hosts.mjs';
import { assertUniqueEntry, discoveryRoots, readDiscoveryRoots } from './lib/discovery.mjs';
import { learn } from './lib/knowledge.mjs';
import { generate, inspectDomain } from './lib/pack.mjs';
import { publish, recover, snapshot } from './lib/rules.mjs';
import { task } from './lib/task.mjs';
import * as adapter from './domain/adapter.mjs';

const root = realpathSync(import.meta.dirname);
const skill = read(join(root, 'domain/skill.json'));
const [op, ...args] = process.argv.slice(2);
const opts = parse(args);

async function check(rules, runtime) {
  const checks = await adapter.test({ rules, runtime, root });
  ensure(Array.isArray(checks) && checks.length, 'Adapter provided no acceptance results');
  return { passed: checks.map(name => line(name)), runtime: runtime.hash, config: runtime.revision };
}

async function main() {
  repo(root);
  if (op === 'check-host' && skill.name === 'skills-creat') {
    const folder = resolve(line(opts.host));
    const name = label(opts.name);
    const roots = discoveryRoots(folder, readDiscoveryRoots(opts['discovery-roots']));
    ensure(roots.length && roots.some(scope => within(scope, folder)),
      'Provide the discovery roots for this harness and project');
    const entry = safe(folder, name, 'SKILL.md');
    assertUniqueEntry(name, entry, roots);
    return { name, entry, roots, ok: true };
  }
  const local = safe(root, '.local');
  return exclusive(local, async () => {
    recover(root);
    const live = snapshot(root);
    if (op === 'rules') return live;
    if (op === 'learn') return learn(root, read(line(opts.file)));
    if (op === 'status') return task({ root, skill, adapter }, op, opts);
    if (op === 'queue') {
      const candidate = read(line(opts.file));
      const dest = safe(local, 'inbox', label(candidate.id) + '.json');
      ensure(!existsSync(dest), 'Already queued');
      save(dest, candidate);
      return { queued: candidate.id };
    }
    for (const item of readdirSync(local, { withFileTypes: true })) {
      if (item.isDirectory() && /^(env|npm)-[a-zA-Z0-9]{6}$/.test(item.name)) {
        rmSync(safe(local, item.name), { recursive: true });
      }
    }
    const work = safe(local, 'work');
    if (existsSync(work)) {
      for (const item of readdirSync(work)) {
        if (/^job-[a-zA-Z0-9]{6}$/.test(item)) rmSync(safe(work, item), { recursive: true });
      }
    }
    inspectDomain(join(root, 'domain'));
    const repair = ['pulse', 'rebuild', 'bind'].includes(op);
    const runtime = await environment(root, {
      repair, ref: op === 'rebuild' ? line(opts.ref) : undefined,
      validate: env => check(live.rules, env), install: adapter.install
    });
    if (op === 'pack' && skill.name === 'skills-creat') {
      return generate('suite', root, resolve(line(opts.source)), opts);
    }
    if (['plan', 'run', 'resume'].includes(op)) {
      ensure(!git(root, 'status', '--porcelain'), 'Use a clean suite checkout for reproducible tasks');
      return task({ root, skill, adapter, live, runtime }, op, opts);
    }
    const validate = rules => check(rules, runtime);
    if (op === 'apply') return publish(root, read(line(opts.file)), validate);
    ensure(['pulse', 'audit', 'bind', 'rebuild'].includes(op), 'Unknown command: ' + op);
    const hosts = bindings(root, skill, {
      host: op === 'bind' ? line(opts.host) : undefined,
      discovery: op === 'bind' ? readDiscoveryRoots(opts['discovery-roots']) : [],
      repair
    });
    const acceptance = await validate(live.rules);
    const inbox = safe(local, 'inbox');
    const processed = [];
    if (op === 'pulse' && existsSync(inbox)) {
      for (const item of readdirSync(inbox).sort()) {
        if (!item.endsWith('.json')) continue;
        const file = safe(inbox, item);
        try {
          const result = await publish(root, read(file), validate);
          processed.push(result);
          rmSync(file);
        } catch (error) {
          processed.push({ item, error: error.message });
          if (existsSync(join(local, 'publishing.json'))) break;
        }
      }
    }
    const active = snapshot(root);
    const result = {
      suite: skill.name, ok: processed.every(item => !item.error), hosts,
      acceptance: active.commit === live.commit ? acceptance : await validate(active.rules),
      processed, active: active.commit, head: git(root, 'rev-parse', 'HEAD'), time: new Date().toISOString()
    };
    if (op === 'pulse') save(safe(local, 'last-pulse.json'), result);
    if (!result.ok) process.exitCode = 1;
    return result;
  });
}

try {
  console.log(JSON.stringify(await main()));
} catch (error) {
  const failure = { ok: false, suite: skill.name, error: error.message, time: new Date().toISOString() };
  console.error(JSON.stringify(failure));
  process.exitCode = 1;
}
