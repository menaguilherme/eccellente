// Benchmark orchestrator, openpyxl-style: parameterized dimensions, each
// mode of the library measured in an isolated subprocess, best of N runs,
// and a self-consistency check (sync and streaming readers must agree).
//
// Usage: node bench/run.mjs        RUNS=n ROWS=n to adjust.
import { spawnSync } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const RUNS = Number(process.env.RUNS ?? 3);
const ROWS = Number(process.env.ROWS ?? 100_000);
const TASKS = ['write', 'write-stream', 'read', 'read-stream'];
const taskScript = fileURLToPath(new URL('./task.mjs', import.meta.url));
const datasetPath = fileURLToPath(new URL(`./.data/dataset-${ROWS}.xlsx`, import.meta.url));
const pkg = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8'));

function runTask(task) {
  const res = spawnSync('npx', ['tsx', taskScript, task], {
    encoding: 'utf8',
    maxBuffer: 64 * 1024 * 1024,
    env: { ...process.env, ROWS: String(ROWS) },
  });
  if (res.status !== 0) {
    throw new Error(`${task} failed:\n${res.stderr}`);
  }
  const lines = res.stdout.trim().split('\n');
  return JSON.parse(lines[lines.length - 1]);
}

console.log(`eccellente ${pkg.version} | node ${process.version} | ${process.arch}`);
console.log(`Dimensions: ${ROWS} rows × 10 cols (${ROWS * 10} cells) | best of ${RUNS}\n`);

if (!existsSync(datasetPath)) {
  console.log('Generating dataset...');
  const gen = runTask('gen');
  console.log(`  dataset: ${(gen.bytes / 1e6).toFixed(1)} MB\n`);
}

const results = [];
for (const task of TASKS) {
  process.stdout.write(task.padEnd(14));
  const runs = [];
  for (let i = 0; i < RUNS; i++) {
    runs.push(runTask(task));
    process.stdout.write('.');
  }
  const best = runs.reduce((a, b) => (a.timeMs < b.timeMs ? a : b));
  results.push({ ...best, task });
  console.log(` ${(best.timeMs / 1000).toFixed(2)}s`);
}

console.log('\n| Mode | Time | Peak RSS | File size |');
console.log('|---|---|---|---|');
for (const r of results) {
  const size = r.bytes !== undefined ? `${(r.bytes / 1e6).toFixed(1)} MB` : '—';
  console.log(`| ${r.task} | ${(r.timeMs / 1000).toFixed(2)}s | ${r.maxRssMb} MB | ${size} |`);
}

// Self-consistency: both readers must see exactly the same data.
const checksums = new Set(results.filter((r) => r.checksum).map((r) => r.checksum));
if (checksums.size === 1) {
  console.log('\n✓ sync and streaming readers agree (identical checksums)');
} else {
  console.log(`\n✗ READER MISMATCH: ${[...checksums].join(' vs ')}`);
  process.exit(1);
}
