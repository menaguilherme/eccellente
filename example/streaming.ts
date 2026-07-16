/**
 * Streaming demo: writes 100k rows with O(row) memory, then reads them back
 * row by row without materializing the sheet.
 *
 *   npm run example:streaming
 */
import { mkdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { openWorkbookStream, StreamingWorkbookWriter } from '../src/index.js';

const outDir = fileURLToPath(new URL('./output/', import.meta.url));
mkdirSync(outDir, { recursive: true });
const path = `${outDir}large.xlsx`;
const ROWS = 100_000;

// Write: rows are deflated straight to disk as you append them.
let t = performance.now();
const writer = await StreamingWorkbookWriter.createFile(path);
const sheet = writer.addSheet('Data');
sheet.addRow(['id', 'customer', 'amount', 'active'], {
  styles: Array(4).fill({ font: { bold: true } }),
});
for (let i = 1; i <= ROWS; i++) {
  sheet.addRow([i, `customer-${i % 1000}`, Math.round(i * 1.37 * 100) / 100, i % 2 === 0]);
}
await writer.finish();
console.log(`✔ ${ROWS} rows written in ${((performance.now() - t) / 1000).toFixed(2)}s → ${path}`);

// Read: one row at a time, memory stays flat no matter the file size.
t = performance.now();
const stream = await openWorkbookStream(path);
let count = 0;
let sum = 0;
for await (const row of stream.rows('Data')) {
  if (row.number === 1) continue; // header
  count++;
  sum += row.values[2] as number;
}
console.log(
  `✔ ${count} rows streamed in ${((performance.now() - t) / 1000).toFixed(2)}s | amount column sum: ${sum.toFixed(2)}`,
);
console.log(`  process peak memory: ${Math.round(process.resourceUsage().maxRSS / 1024)} MB`);
