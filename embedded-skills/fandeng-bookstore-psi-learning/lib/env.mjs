import { existsSync, mkdtempSync, readdirSync, renameSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join, resolve } from 'node:path';
import { command, digest, ensure, git, hashFile, json, read, safe, save, write } from './io.mjs';

function spec(root, revision) {
  const files = ['package.json', 'package-lock.json'];
  const names = git(root, 'ls-tree', '--name-only', revision, '--', ...files.map(f => 'domain/' + f));
  const configs = {};
  if (names) {
    for (const file of files) configs[file] = JSON.parse(git(root, 'show', revision + ':domain/' + file));
    const lock = configs['package-lock.json'];
    ensure(lock.lockfileVersion === 3 && lock.packages, 'Expected npm lockfile v3');
    for (const [key, value] of Object.entries(lock.packages)) {
      if (!key) continue;
      ensure(/^https:\/\//.test(value.resolved) && value.integrity?.startsWith('sha512-'),
        'Require HTTPS distribution and integrity for ' + key);
    }
  }
  if (git(root, 'ls-tree', '--name-only', revision, '--', 'domain/environment.json')) {
    configs['environment.json'] = JSON.parse(git(root, 'show', revision + ':domain/environment.json'));
  }
  const platform = [process.version, process.platform, process.arch];
  return { revision, configs, hash: digest(json({ platform, configs })) };
}

function npmCli() {
  const bin = dirname(process.execPath);
  const locations = [join(bin, 'node_modules/npm/bin/npm-cli.js'), resolve(bin, '../lib/node_modules/npm/bin/npm-cli.js')];
  const cli = locations.find(existsSync);
  ensure(cli, 'Use a Node distribution with bundled npm');
  return cli;
}

function tree(dir, prefix = '') {
  const hashes = {};
  for (const item of readdirSync(dir, { withFileTypes: true })) {
    const path = prefix + item.name;
    const full = join(dir, item.name);
    ensure(!item.isSymbolicLink(), 'Unexpected runtime link: ' + path);
    if (item.isDirectory()) Object.assign(hashes, tree(full, path + '/'));
    else if (path !== 'installed.json') hashes[path] = hashFile(full);
  }
  return hashes;
}

function runtime(dir, config) {
  const installed = read(safe(dir, 'installed.json'));
  ensure(installed.hash === config.hash && installed.tree === digest(json(tree(dir))), 'Runtime drift');
  const load = createRequire(join(dir, 'package.json'));
  return {
    dir, hash: config.hash, revision: config.revision, recipe: config.configs['environment.json'],
    require(name) {
      ensure(Object.hasOwn(config.configs['package.json']?.dependencies ?? {}, name), 'Undeclared dependency: ' + name);
      const entry = load.resolve(name);
      ensure(entry.startsWith(join(dir, 'node_modules') + '/')
        || entry.startsWith(join(dir, 'node_modules') + '\\'), 'Dependency outside runtime');
      return load(entry);
    }
  };
}

export async function environment(root, { repair, ref, validate, install }) {
  const dir = safe(root, '.local/runtime');
  const pin = safe(root, '.local/environment.json');
  const selected = ref ?? (existsSync(pin) ? read(pin).revision : 'HEAD');
  const revision = git(root, 'rev-parse', '--verify', '--end-of-options', selected + '^{commit}');
  const config = spec(root, revision);
  const recipe = config.configs['environment.json'];
  ensure(Boolean(recipe) === (typeof install === 'function'), 'Pair environment.json with an install function');
  if (!ref) {
    try {
      return runtime(dir, config);
    } catch (error) {
      if (!repair) throw error;
    }
  }
  const stage = mkdtempSync(join(root, '.local/env-'));
  const cache = mkdtempSync(join(root, '.local/npm-'));
  try {
    for (const [file, data] of Object.entries(config.configs)) write(join(stage, file), json(data));
    if (config.configs['package.json']) {
      command(stage, process.execPath, [npmCli(), 'ci', '--ignore-scripts', '--no-bin-links',
        '--no-fund', '--no-audit', '--fetch-retries=1', '--cache', cache]);
    }
    if (recipe) await install({ dir: stage, cache, recipe });
    save(join(stage, 'installed.json'), { hash: config.hash, tree: digest(json(tree(stage))) });
    await validate(runtime(stage, config));
    rmSync(dir, { recursive: true, force: true, maxRetries: 3 });
    renameSync(stage, dir);
    if (ref) save(pin, { revision });
    return runtime(dir, config);
  } finally {
    for (const path of [stage, cache]) rmSync(path, { recursive: true, force: true, maxRetries: 3 });
  }
}
