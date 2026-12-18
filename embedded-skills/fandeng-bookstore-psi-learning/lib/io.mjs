import { execFileSync } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { existsSync, linkSync, lstatSync, mkdirSync, readFileSync, realpathSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, relative, resolve, sep, isAbsolute } from 'node:path';
import { DatabaseSync } from 'node:sqlite';

export function ensure(ok, reason) {
  if (!ok) throw new Error(reason);
}

export function label(value) {
  ensure(typeof value === 'string' && /^[a-z0-9]+(-[a-z0-9]+)*$/.test(value)
    && value.length <= 64 && !/^(con|prn|aux|nul|com\d|lpt\d)$/.test(value), 'Invalid name: ' + value);
  return value;
}

export function line(value, max = 1024) {
  ensure(typeof value === 'string' && value.trim() === value && value.length > 0
    && value.length <= max && !/[\x00-\x1f\x7f]/.test(value), 'Expected one non-empty line');
  return value;
}

export const json = value => JSON.stringify(value, null, 2) + '\n';
export const read = file => JSON.parse(readFileSync(file, 'utf8').replace(/^\uFEFF/, ''));
export const digest = bytes => createHash('sha256').update(bytes).digest('hex');
export const hashFile = file => digest(readFileSync(file));

export function within(root, target) {
  const rel = relative(root, target);
  return rel !== '..' && !rel.startsWith('..' + sep) && !isAbsolute(rel);
}

// Refuse link traversal, including a link at the final component.
export function safe(root, ...names) {
  const dest = resolve(root, ...names);
  ensure(within(root, dest), 'Outside root: ' + dest);
  let current = root;
  for (const part of relative(root, dest).split(sep)) {
    current = join(current, part);
    const info = lstatSync(current, { throwIfNoEntry: false });
    if (!info) break;
    ensure(!info.isSymbolicLink(), 'Link in path: ' + current);
  }
  return dest;
}

export function write(file, bytes, { createOnly = false } = {}) {
  mkdirSync(dirname(file), { recursive: true });
  const temp = file + '.' + randomUUID() + '.tmp';
  try {
    writeFileSync(temp, bytes, { flag: 'wx', flush: true });
    if (createOnly) linkSync(temp, file);
    else renameSync(temp, file);
  } finally {
    rmSync(temp, { force: true });
  }
}

export function save(file, data) {
  write(file, json(data));
}

// SQLite releases the OS lock even when a process is killed mid-operation.
export async function exclusive(dir, fn) {
  mkdirSync(dir, { recursive: true });
  const db = new DatabaseSync(safe(dir, 'lock.sqlite'));
  try {
    db.exec('PRAGMA busy_timeout=60000; BEGIN IMMEDIATE');
    return await fn();
  } finally {
    db.close();
  }
}

export function command(dir, program, args, options = {}) {
  try {
    return execFileSync(program, args, {
      cwd: dir, windowsHide: true, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'],
      timeout: 120000, maxBuffer: 16 * 1024 * 1024, ...options
    }).trim();
  } catch (error) {
    const details = [error.stderr, error.stdout].filter(Boolean).join('\n') || error.message;
    throw new Error(program + ' ' + args[0] + ' failed: ' + details.slice(-1500));
  }
}

export function git(root, ...args) {
  const env = { ...process.env };
  for (const key of ['GIT_DIR', 'GIT_WORK_TREE', 'GIT_INDEX_FILE', 'GIT_COMMON_DIR', 'GIT_OBJECT_DIRECTORY']) delete env[key];
  return command(root, 'git', args, { env });
}

export function repo(root) {
  ensure(existsSync(join(root, '.git')) && realpathSync(git(root, 'rev-parse', '--show-toplevel')) === realpathSync(root),
    'Expected independent Git root: ' + root);
}

export function attribution(harness, model) {
  return 'Agent-Harness: ' + line(harness, 160) + '\nAgent-Model: ' + line(model, 160);
}

export function parse(args) {
  const opts = Object.create(null);
  for (let i = 0; i < args.length; i += 2) {
    const key = args[i];
    ensure(/^--[a-z][a-z-]*$/.test(key) && args[i+1] && !(key.slice(2) in opts), 'Invalid option: ' + key);
    opts[key.slice(2)] = args[i+1];
  }
  return opts;
}
