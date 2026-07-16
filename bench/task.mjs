// One benchmark task in an isolated process: `tsx bench/task.mjs <task>`.
// Prints a single JSON line with the measurement.
import { mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { checksumKey, newChecksum, ROWS, rowValues, updateChecksum } from './data.mjs';

const [task] = process.argv.slice(2);
const dataDir = fileURLToPath(new URL('./.data/', import.meta.url));
const datasetPath = `${dataDir}dataset-${ROWS}.xlsx`;

async function write() {
  const { Workbook } = await import('../src/index.ts');
  const t0 = performance.now();
  const wb = new Workbook();
  const ws = wb.addSheet('Data');
  for (let i = 0; i < ROWS; i++) {
    const values = rowValues(i);
    const row = i + 1;
    for (let c = 0; c < values.length; c++) {
      ws.cell(row, c + 1).value = values[c];
    }
  }
  const buffer = wb.toBuffer();
  return { timeMs: performance.now() - t0, bytes: buffer.byteLength, buffer };
}

async function writeStream() {
  const { StreamingWorkbookWriter } = await import('../src/index.ts');
  const out = `${dataDir}stream-out.xlsx`;
  const t0 = performance.now();
  const writer = await StreamingWorkbookWriter.createFile(out);
  const sheet = writer.addSheet('Data');
  for (let i = 0; i < ROWS; i++) sheet.addRow(rowValues(i));
  await writer.finish();
  return { timeMs: performance.now() - t0, bytes: statSync(out).size };
}

async function read() {
  const { readWorkbookSync } = await import('../src/index.ts');
  const bytes = readFileSync(datasetPath);
  const t0 = performance.now();
  const wb = readWorkbookSync(bytes);
  const acc = newChecksum();
  for (const row of wb.sheet(0).rows()) {
    for (const cell of row.cells) updateChecksum(acc, cell.value);
  }
  return { timeMs: performance.now() - t0, checksum: checksumKey(acc) };
}

async function readStream() {
  const { openWorkbookStream } = await import('../src/index.ts');
  const t0 = performance.now();
  const stream = await openWorkbookStream(datasetPath);
  const acc = newChecksum();
  for await (const row of stream.rows(0)) {
    for (const value of row.values) {
      if (value !== null) updateChecksum(acc, value);
    }
  }
  return { timeMs: performance.now() - t0, checksum: checksumKey(acc) };
}

const TASKS = {
  write,
  'write-stream': writeStream,
  read,
  'read-stream': readStream,
  gen: async () => {
    mkdirSync(dataDir, { recursive: true });
    const result = await write();
    writeFileSync(datasetPath, result.buffer);
    return { timeMs: result.timeMs, bytes: result.bytes };
  },
};

const fn = TASKS[task];
if (!fn) {
  console.error(`Unknown task "${task}" (${Object.keys(TASKS).join(', ')})`);
  process.exit(1);
}

const { buffer: _drop, ...result } = await fn();
// Node normalizes maxRSS to kilobytes on all platforms.
const maxRssMb = Math.round(process.resourceUsage().maxRSS / 1024);
console.log(JSON.stringify({ task, maxRssMb, ...result }));
