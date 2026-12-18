import { existsSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { join, resolve } from 'node:path';
import { tmpdir } from 'node:os';

const SUITE_ROOT = import.meta.dirname;
const ASC = join(SUITE_ROOT, 'asc.mjs');

function parseArgs(argv) {
  const opts = {};
  for (let i = 0; i < argv.length; i++) {
    if (argv[i].startsWith('--')) {
      const k = argv[i].slice(2);
      const nxt = argv[i + 1];
      if (!nxt || nxt.startsWith('--')) opts[k] = true;
      else { opts[k] = nxt; i++; }
    }
  }
  return opts;
}

function runAsc(args) {
  const r = spawnSync(process.execPath, [ASC, ...args], {
    cwd: SUITE_ROOT,
    encoding: 'utf8',
    windowsHide: true,
    maxBuffer: 32 * 1024 * 1024,
  });
  if (r.error) throw r.error;
  if (r.status !== 0) {
    throw new Error((r.stderr || r.stdout || `asc ${args.join(' ')} failed`).trim());
  }
  return JSON.parse((r.stdout || '').trim());
}

function main() {
  const opts = parseArgs(process.argv.slice(2));
  if (opts.help || !opts.proposal) {
    console.log('Usage: node evolve.mjs --proposal <asc-rules-proposal.json> --harness "<Harness>" --model "<Model>" [--title "..."]');
    process.exit(opts.help ? 0 : 1);
  }
  const propPath = resolve(String(opts.proposal));
  if (!existsSync(propPath)) throw new Error(`Proposal file not found: ${propPath}`);
  const harness = String(opts.harness || 'WorkBuddy');
  const model = String(opts.model || 'AI-Agent');

  const prop = JSON.parse(readFileSync(propPath, 'utf8'));
  const patch = prop.rules_patch || {};
  const entries = Object.entries(patch);
  if (!entries.length) {
    console.log(JSON.stringify({ ok: true, applied: false, reason: 'Proposal contains no new rules to apply.' }, null, 2));
    return;
  }

  const [rawId, ruleBody] = entries[0];
  const ruleId = String(opts.id || prop.rule_id || rawId).replace(/[^a-zA-Z0-9._-]/g, '-');
  const title = String(opts.title || `门店迭代纠偏沉淀：${ruleId}`);
  const stamp = Date.now();
  const learnTmp = join(tmpdir(), `asc-learn-${stamp}.json`);
  const applyTmp = join(tmpdir(), `asc-apply-${stamp}.json`);

  try {
    const learnPayload = {
      id: ruleId,
      title,
      problem: `门店月度实操中出现的新品类归属、成本单价或采购折扣差异（来源：${prop.generated_from || propPath}）。`,
      method: `经店员核对确认后，将纠偏映射沉淀为 ASC rules.json 可逆规则事件，供后续月份自动命中：${JSON.stringify(ruleBody)}`,
      evidence: `由套件 Stage/运行比对引擎生成并经门店复核确认（${prop.generated_from || 'proposal'}）。`,
      harness,
      model,
    };
    writeFileSync(learnTmp, JSON.stringify(learnPayload, null, 2), 'utf8');
    const learned = runAsc(['learn', '--file', learnTmp]);

    const currentRules = runAsc(['rules']);
    const applyPayload = {
      id: ruleId,
      source: learned.source,
      harness,
      model,
      base: currentRules.commit,
      kind: 'add',
      rule: ruleBody,
    };
    writeFileSync(applyTmp, JSON.stringify(applyPayload, null, 2), 'utf8');
    const applied = runAsc(['apply', '--file', applyTmp]);

    console.log(JSON.stringify({ ok: true, applied: true, learned, result: applied }, null, 2));
  } finally {
    for (const f of [learnTmp, applyTmp]) {
      if (existsSync(f)) rmSync(f, { force: true });
    }
  }
}

try {
  main();
} catch (err) {
  console.error(JSON.stringify({ ok: false, error: err.message }));
  process.exit(1);
}
