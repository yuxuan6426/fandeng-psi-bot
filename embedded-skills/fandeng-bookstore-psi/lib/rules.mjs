import { existsSync, readFileSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { attribution, digest, ensure, git, hashFile, json, label, line, read, safe, save, write } from './io.mjs';

const ref = 'refs/asc/live';
const file = 'rules.json';
const journal = '.local/publishing.json';
const head = root => git(root, 'rev-parse', 'HEAD');
const ledger = (root, id) => JSON.parse(git(root, 'show', id + ':' + file));
const fingerprint = value => digest(json(value));

export function fold(book) {
  ensure(book.schema === 1 && Array.isArray(book.events), 'Invalid rules ledger');
  const active = new Map();
  const seen = new Set();
  for (const event of book.events) {
    const id = label(event.id);
    ensure(!seen.has(id), 'Reused event ID: ' + id);
    seen.add(id);
    if (event.kind === 'add') {
      ensure(typeof event.rule === 'object' && event.rule !== null, 'Missing rule');
      active.set(id, event.rule);
    } else {
      ensure(event.kind === 'remove' && active.delete(label(event.target)), 'Unknown active rule');
    }
    ensure(event.acceptance?.sha256 === fingerprint(Object.fromEntries(active)), 'Validation receipt mismatch');
  }
  return Object.fromEntries(active);
}

function activate(root, base, next, expected) {
  const book = ledger(root, next);
  ensure(fingerprint(book) === expected, 'Committed content differs from tested ledger');
  fold(book);
  git(root, 'update-ref', ref, next, base);
}

export function current(root) {
  const live = git(root, 'for-each-ref', '--format=%(objectname)', ref);
  if (!live) {
    const initial = git(root, 'log', '-1', '--format=%H', '--', file);
    const book = ledger(root, initial);
    fold(book);
    git(root, 'update-ref', ref, initial, '0'.repeat(initial.length));
    return initial;
  }
  return live;
}

// The transaction owns exactly one tracked path. A different edit always wins.
export function recover(root) {
  const path = safe(root, journal);
  if (!existsSync(path)) return;
  const tx = read(path);
  const tip = head(root);
  const live = current(root);
  if (tip === tx.parent) {
    const content = readFileSync(join(root, file), 'utf8');
    const before = json(ledger(root, tip));
    if (content !== before) {
      ensure(digest(content) === tx.sha256, 'Concurrent ledger edit; inspect publishing journal');
      write(join(root, file), before);
    }
  } else {
    ensure(git(root, 'rev-parse', tip + '^') === tx.parent, 'Unexpected history during publication');
    ensure(live === tx.base || live === tip, 'Live revision moved');
    if (live !== tip) activate(root, tx.base, tip, tx.sha256);
  }
  rmSync(path);
}

export function snapshot(root) {
  const commit = current(root);
  const book = ledger(root, commit);
  return { commit, rules: fold(book), book };
}

export function pinnedRules(root, commit, revision) {
  ensure(/^(?:[a-f0-9]{40}|[a-f0-9]{64})$/.test(commit), 'Invalid task rule revision');
  git(root, 'merge-base', '--is-ancestor', commit, revision);
  return fold(ledger(root, commit));
}

function eventFrom(candidate) {
  const { id, source, harness, model, base, kind, rule, target } = candidate;
  label(id);
  line(source);
  ensure(/^okf\/[a-zA-Z0-9_/-]+\.md$/.test(source), 'Expected a suite OKF source');
  attribution(harness, model);
  ensure(typeof base === 'string' && /^(?:[a-f0-9]{40}|[a-f0-9]{64})$/.test(base), 'Expected full base commit');
  ensure(['add', 'remove'].includes(kind), 'Unknown candidate type');
  const change = kind === 'add' ? { rule } : { target: label(target) };
  return { id, source, harness, model, base, kind, ...change };
}

export async function publish(root, candidate, validate) {
  const event = eventFrom(candidate);
  const { commit, book, rules } = snapshot(root);
  const existing = book.events.find(entry => entry.id === event.id);
  if (existing) {
    ensure(fingerprint(eventFrom(existing)) === fingerprint(event), 'Conflicting event ID');
    return { id: event.id, commit, duplicate: true };
  }
  git(root, 'merge-base', '--is-ancestor', event.base, commit);
  const sourceFile = safe(root, 'domain', event.source);
  git(root, 'ls-files', '--error-unmatch', '--', 'domain/' + event.source);
  event.sourceSha256 = hashFile(sourceFile);
  const parent = head(root);
  git(root, 'merge-base', '--is-ancestor', commit, parent);
  ensure(!git(root, 'status', '--porcelain'), 'Commit local edits before publishing rules');
  ensure(fingerprint(ledger(root, parent)) === fingerprint(book), 'Unpublished ledger divergence');
  const changes = new Map(Object.entries(rules));
  if (event.kind === 'add') changes.set(event.id, event.rule);
  else ensure(changes.delete(event.target), 'Unknown active rule');
  const checked = await validate(Object.fromEntries(changes));
  event.acceptance = {
    parent, live: commit, sha256: fingerprint(Object.fromEntries(changes)), checks: checked, at: new Date().toISOString()
  };
  book.events.push(event);
  fold(book);
  ensure(head(root) === parent && !git(root, 'status', '--porcelain'), 'Changes during validation');
  const sha256 = fingerprint(book);
  const message = ['ASC ' + event.kind + ' ' + event.id, '', 'Source: ' + event.source,
    'Acceptance-SHA256: ' + event.acceptance.sha256, attribution(event.harness, event.model)].join('\n');
  save(join(root, journal), { parent, base: commit, sha256 });
  try {
    save(join(root, file), book);
    git(root, 'commit', '--only', '-m', message, '--', file);
    const next = head(root);
    ensure(git(root, 'rev-parse', next + '^') === parent, 'Concurrent Git commit');
    activate(root, commit, next, sha256);
    rmSync(join(root, journal));
    return { id: event.id, commit: next, acceptance: event.acceptance };
  } catch (error) {
    if (head(root) === parent) recover(root);
    throw error;
  }
}
