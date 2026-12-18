import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { join, relative, resolve } from 'node:path';
import { pinnedRules } from './rules.mjs';
import { ensure, exclusive, git, hashFile, label, line, read, safe, save, within, write } from './io.mjs';

function artifact(base, file) {
  return { path: relative(base, file).replaceAll('\\', '/'), sha256: hashFile(file) };
}

function verify(base, record) {
  const file = safe(base, record.path);
  ensure(hashFile(file) === record.sha256, 'Project artifact changed: ' + record.path);
  return file;
}

export async function task(ctx, op, opts) {
  const { root, skill, adapter, live, runtime } = ctx;
  const project = realpathSync(resolve(line(opts.project)));
  ensure(!within(project, root) && !within(root, project), 'Choose a separate project');
  const id = label(opts.task);
  const folder = safe(project, '.asc', 'tasks', id);
  const file = safe(folder, 'task.json');
  const steps = adapter.steps;
  ensure(Array.isArray(steps) && steps.length && new Set(steps.map(s => label(s.name))).size === steps.length,
    'Task adapter needs distinct named steps');
  return exclusive(folder, async () => {
    const revision = git(root, 'rev-parse', 'HEAD');
    if (op === 'plan') {
      ensure(!existsSync(file), 'Task already exists');
      const input = safe(project, line(opts.input));
      const output = safe(project, line(opts.output));
      ensure(!existsSync(output) && !within(join(project, '.asc'), output), 'Choose a new output file');
      const record = {
        schema: 1, task: id, goal: line(opts.goal), suite: skill.name, revision,
        rules: live.commit, runtime: runtime.hash, input: artifact(project, input),
        output: relative(project, output).replaceAll('\\', '/'), status: 'planned', completed: []
      };
      save(file, record);
      return record;
    }
    const record = read(file);
    ensure(record.schema === 1 && record.task === id && record.suite === skill.name, 'Wrong task or suite');
    if (op === 'status') return record;
    if (record.status === 'delivered') {
      verify(project, record.result);
      return record;
    }
    ensure(/^(?:[a-f0-9]{40}|[a-f0-9]{64})$/.test(record.revision), 'Invalid task revision');
    const changed = git(root, 'diff', '--name-only', record.revision, revision, '--', '.', ':(exclude)rules.json');
    ensure(!changed && record.runtime === runtime.hash,
      'Suite or runtime changed; restore recorded versions or plan a new task');
    const rules = pinnedRules(root, record.rules, record.revision);
    const output = safe(project, record.output);
    ensure(!within(join(project, '.asc'), output), 'Invalid output');
    let previous = verify(project, record.input);
    for (const [i, checkpoint] of record.completed.entries()) {
      ensure(steps[i]?.name === checkpoint.step, 'Unexpected checkpoint');
      previous = verify(project, checkpoint);
    }
    ensure(!opts.until || steps.some(s => s.name === opts.until), 'Unknown stop step');
    const work = safe(root, '.local/work');
    mkdirSync(work, { recursive: true });
    const temp = mkdtempSync(join(work, 'job-'));
    try {
      for (const step of steps.slice(record.completed.length)) {
        record.status = 'running';
        record.next = step.name;
        save(file, record);
        const result = await step.run(readFileSync(previous), { temp, rules, runtime });
        ensure(typeof result === 'string' || result instanceof Uint8Array, 'Expected text or binary output');
        previous = safe(folder, 'stages', step.name);
        write(previous, result);
        record.completed.push({ step: step.name, ...artifact(project, previous) });
        record.next = steps[record.completed.length]?.name ?? 'deliver';
        record.status = 'checkpoint';
        save(file, record);
        if (step.name === opts.until) return record;
      }
      const accepted = await adapter.verify(readFileSync(previous), { rules, runtime });
      ensure(accepted !== false, 'Domain verification rejected the output');
      if (existsSync(output)) ensure(hashFile(output) === hashFile(previous), 'Output conflict');
      else write(output, readFileSync(previous), { createOnly: true });
      record.result = artifact(project, output);
      record.status = 'delivered';
      delete record.next;
      save(file, record);
      return record;
    } finally {
      rmSync(temp, { recursive: true, force: true, maxRetries: 3 });
    }
  });
}
