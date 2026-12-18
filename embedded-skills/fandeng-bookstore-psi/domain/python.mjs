import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { existsSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';

function isUsablePython(exe) {
  const probe = spawnSync(exe, ['-B', '-c', 'import sys;print(f"{sys.version_info[0]}.{sys.version_info[1]}")'], {
    encoding: 'utf8',
    windowsHide: true,
    timeout: 15000,
  });
  if (probe.error || probe.status !== 0) return null;
  const ver = (probe.stdout || '').trim();
  const m = ver.match(/^(\d+)\.(\d+)$/);
  if (!m) return null;
  const major = Number(m[1]);
  const minor = Number(m[2]);
  if (major !== 3 || minor < 10) return null;
  return { exe, version: ver, major, minor };
}

export function resolvePythonExe() {
  const candidates = [];
  if (process.env.PSI_PYTHON && existsSync(process.env.PSI_PYTHON)) {
    candidates.push(process.env.PSI_PYTHON);
  }
  if (process.platform === 'win32') {
    const home = homedir();
    for (const p of [
      'C:\\ProgramData\\miniconda3\\python.exe',
      'C:\\ProgramData\\anaconda3\\python.exe',
      join(home, 'miniconda3', 'python.exe'),
      join(home, 'anaconda3', 'python.exe'),
    ]) {
      if (existsSync(p)) candidates.push(p);
    }
    candidates.push('python', 'py');
  } else {
    candidates.push('python3', 'python');
  }
  for (const cand of candidates) {
    const ok = isUsablePython(cand);
    if (ok) return ok.exe;
  }
  throw new Error('Python 3.10+ not found. Install Python 3.10+ (or Miniconda) or set PSI_PYTHON.');
}

export function python(args, directory, options = {}) {
  const exe = resolvePythonExe();
  const env = {
    ...process.env,
    ...(options.env || {}),
    PYTHONDONTWRITEBYTECODE: '1',
    PYTHONUTF8: '1',
    PYTHONPATH: directory ? join(directory, 'python-libs') : process.env.PYTHONPATH || '',
  };
  const result = spawnSync(exe, ['-B', ...args], {
    env,
    input: options.input,
    stdio: options.stdio || 'pipe',
    encoding: options.encoding ?? 'utf8',
    maxBuffer: 64 * 1024 * 1024,
    windowsHide: true,
    timeout: options.timeout || 180000,
  });
  if (result.error) throw result.error;
  return result;
}

export function install({ dir, recipe }) {
  const exe = resolvePythonExe();
  const info = isUsablePython(exe);
  assert.ok(info && info.major === 3 && info.minor >= 10, `Expected Python >=3.10, got ${info?.version || 'none'} from ${exe}`);

  const file = join(dir, 'requirements.lock');
  writeFileSync(file, recipe.requirements.join('\n') + '\n');
  const wheelhouse = process.env.ASC_WHEELHOUSE;
  const source = wheelhouse ? ['--no-index', '--find-links', wheelhouse] : [];
  const result = spawnSync(
    exe,
    [
      '-m', 'pip', 'install',
      '--disable-pip-version-check',
      '--require-hashes',
      '--only-binary=:all:',
      '--no-compile',
      '--no-cache-dir',
      '--target', join(dir, 'python-libs'),
      '-r', file,
      ...source,
    ],
    { encoding: 'utf8', timeout: 180000, windowsHide: true }
  );
  if (result.error) throw result.error;
  assert.equal(result.status, 0, result.stderr || result.stdout);
}
