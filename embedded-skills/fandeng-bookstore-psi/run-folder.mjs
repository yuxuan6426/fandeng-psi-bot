import { existsSync, mkdirSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { basename, dirname, join, resolve } from 'node:path';
import { python } from './domain/python.mjs';

const SUITE_ROOT = import.meta.dirname;
const ENGINE = join(SUITE_ROOT, 'domain', 'fandeng_engine.py');
const ASC = join(SUITE_ROOT, 'asc.mjs');
const RUNTIME_DIR = join(SUITE_ROOT, '.local', 'runtime');

function usage() {
  console.log([
    'AI-Native Single-Folder Entrypoint — 樊登书店（书野） (fandeng-bookstore-psi)',
    '',
    'Usage:',
    '  node run-folder.mjs "<input-dir>" [--year YYYY] [--month M] [--stage stage1-draft|stage2-finalize] [--preparer NAME] [--leader NAME]',
    '',
    'Behavior:',
    '  - Reads monthly source files from <input-dir> (prefers .xlsx over same-name .pdf)',
    '  - Automatically writes all deliverables into sibling folder: <parent>/<input_basename>_产出',
    '  - Automatically infers year/month and discovers prior-month finance workbook in sibling folders',
  ].join('\n'));
}

function parseArgs(argv) {
  const pos = [];
  const opts = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '-h' || a === '--help') { opts.help = true; continue; }
    if (a.startsWith('--')) {
      const k = a.slice(2);
      const nxt = argv[i + 1];
      if (!nxt || nxt.startsWith('--')) opts[k] = true;
      else { opts[k] = nxt; i++; }
    } else {
      pos.push(a);
    }
  }
  return { pos, opts };
}

function inferYearMonth(inputDir) {
  const texts = [basename(inputDir)];
  try {
    for (const f of readdirSync(inputDir)) texts.push(f);
  } catch {}
  for (const t of texts) {
    const m = t.match(/(20\d{2})[-_年.]?(1[0-2]|0?[1-9])(?:月|\b|[^\d])/);
    if (m) return { year: Number(m[1]), month: Number(m[2]) };
  }
  for (const t of texts) {
    const m = t.match(/(?:^|[^\d])(1[0-2]|[1-9])月/);
    if (m) return { year: new Date().getFullYear(), month: Number(m[1]) };
  }
  const now = new Date();
  return { year: now.getFullYear(), month: now.getMonth() + 1 };
}

function findPriorFinance(inputDir, year, month) {
  const prevY = month === 1 ? year - 1 : year;
  const prevM = month === 1 ? 12 : month - 1;
  const parent = dirname(inputDir);
  const tagYM = `${prevY}年${prevM}月`;
  const tagIso = `${prevY}-${String(prevM).padStart(2, '0')}`;
  const candidates = [];
  try {
    for (const entry of readdirSync(parent, { withFileTypes: true })) {
      if (!entry.isDirectory()) continue;
      const d = join(parent, entry.name);
      if (resolve(d) === resolve(inputDir)) continue;
      if (!entry.name.includes('_产出') && !entry.name.includes(tagYM) && !entry.name.includes(tagIso)) continue;
      for (const f of readdirSync(d)) {
        if (!f.endsWith('.xlsx') || f.startsWith('~$')) continue;
        if (f.includes('发财务') && (f.includes(tagYM) || f.includes(`${prevM}月`) || entry.name.includes(tagIso))) {
          candidates.push(join(d, f));
        }
      }
    }
  } catch {}
  return candidates[0] || null;
}

function runNode(args, cwd) {
  const r = spawnSync(process.execPath, args, { cwd, encoding: 'utf8', windowsHide: true, maxBuffer: 64 * 1024 * 1024 });
  if (r.error) throw r.error;
  if (r.status !== 0) {
    throw new Error((r.stderr || r.stdout || `node ${args.join(' ')} failed`).trim());
  }
  return (r.stdout || '').trim();
}

function ensureRuntime() {
  if (!existsSync(join(RUNTIME_DIR, 'installed.json'))) {
    runNode([ASC, 'pulse'], SUITE_ROOT);
  }
}

function main() {
  const { pos, opts } = parseArgs(process.argv.slice(2));
  if (opts.help || !pos.length) {
    usage();
    process.exit(opts.help ? 0 : 1);
  }
  const inputDir = resolve(pos[0]);
  if (!existsSync(inputDir) || !statSync(inputDir).isDirectory()) {
    throw new Error(`Input directory not found: ${inputDir}`);
  }
  ensureRuntime();

  const inferred = inferYearMonth(inputDir);
  const year = opts.year ? Number(opts.year) : inferred.year;
  const month = opts.month ? Number(opts.month) : inferred.month;

  // Sibling output directory: <parent>/<input_basename>_产出
  const outputRoot = resolve(dirname(inputDir), `${basename(inputDir)}_产出`);
  mkdirSync(outputRoot, { recursive: true });

  const stamp = new Date().toISOString().replace(/[-:TZ.]/g, '').slice(0, 14);
  let targetOut = outputRoot;
  const prepArgs = [ENGINE, 'prepare', '--year', String(year), '--month', String(month), '--input-dir', inputDir];

  let stage = opts.stage || '';
  if (!stage) { const files = readdirSync(inputDir).filter(f => f.endsWith('.xlsx') && !f.startsWith('~$')); const hasReviewedWorkbook = files.some(f => /人工复核工作底稿|人工改后|复核后/.test(f)); stage = hasReviewedWorkbook ? 'stage2-finalize' : 'stage1-draft'; }
  targetOut = join(outputRoot, stage === 'stage1-draft' ? '阶段1_人工复核底稿' : '阶段2_发财务定稿'); mkdirSync(targetOut, { recursive: true }); prepArgs.push('--stage', stage);
  if (opts.leader) prepArgs.push('--leader', String(opts.leader));
  if (opts['edited-workbook']) prepArgs.push('--edited-workbook', resolve(String(opts['edited-workbook'])));

  const prior = opts['prior-finance'] ? resolve(String(opts['prior-finance'])) : null;
  if (prior && existsSync(prior)) prepArgs.push('--prior-finance', prior);
  if (opts.preparer) prepArgs.push('--preparer', String(opts.preparer));
  

  const jobFile = join(targetOut, `job-${stamp}.json`);
  const manifestFile = join(targetOut, `manifest-${stamp}.json`);
  prepArgs.push('--output-dir', targetOut, '--job', jobFile);

  const prep = python(prepArgs, RUNTIME_DIR);
  if (prep.status !== 0) {
    throw new Error((prep.stderr || prep.stdout || 'prepare failed').trim());
  }

  const taskId = `fandeng-${year}${String(month).padStart(2, '0')}-${stamp}`;
  const goal = `樊登书店（书野） ${year}年${month}月月度进销存发财务报表（同级目录自动产出）`;

  runNode([ASC, 'plan', '--project', targetOut, '--task', taskId, '--goal', goal, '--input', basename(jobFile), '--output', basename(manifestFile)], targetOut);
  runNode([ASC, 'run', '--project', targetOut, '--task', taskId], targetOut);
  const status = JSON.parse(runNode([ASC, 'status', '--project', targetOut, '--task', taskId], targetOut));
  const manifest = JSON.parse(readFileSync(manifestFile, 'utf8'));

  const proposalArt = (manifest.artifacts || []).find(a => a.role === 'asc_rules_proposal');
  const out = {
    ok: status.status === 'delivered',
    suite: 'fandeng-bookstore-psi',
    inputDir,
    outputDir: targetOut,
    year,
    month,
    priorFinanceAutoDetected: prior,
    task: taskId,
    status: status.status,
    summary: manifest.summary,
    artifacts: manifest.artifacts,
    nextSelfGrowthAction: proposalArt
      ? `发现可沉淀的新规则提案：${proposalArt.path}。请在对话中向店员汇报确认后执行：node "${join(SUITE_ROOT, 'evolve.mjs')}" --proposal "${proposalArt.path}" --harness "<Harness>" --model "<Model>"`
      : null,
  };
  console.log(JSON.stringify(out, null, 2));
}

try {
  main();
} catch (err) {
  console.error(JSON.stringify({ ok: false, suite: 'fandeng-bookstore-psi', error: err.message }));
  process.exit(1);
}
