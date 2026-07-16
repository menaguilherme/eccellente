// Deterministic dataset shared by all benchmark tasks. Dimensions are
// parameterizable (openpyxl-style): ROWS and COLS via environment.
export const ROWS = Number(process.env.ROWS ?? 100_000);
export const COLS = 10;

// Accented names and the em-dash below are deliberate: they keep multi-byte
// UTF-8 in the dataset, which exercises chunk-boundary decoding.
const CITIES = [
  'Zürich',
  'Kraków',
  'Malmö',
  'Bogotá',
  'Montréal',
  'München',
  'Düsseldorf',
  'Reykjavík',
  'Córdoba',
  'Genève',
];
const CATEGORIES = ['electronics', 'food', 'clothing', 'books', 'services'];

// Small deterministic PRNG (mulberry32) so every process sees the same data.
function mulberry32(seed) {
  return () => {
    seed |= 0;
    seed = (seed + 0x6d2b79f5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const NAME_POOL_SIZE = 500;
const namePool = [];
{
  const rand = mulberry32(42);
  for (let i = 0; i < NAME_POOL_SIZE; i++) {
    namePool.push(
      `customer-${String(i).padStart(4, '0')}-${CITIES[Math.floor(rand() * CITIES.length)]}`,
    );
  }
}

/** The values of row i (0-based). */
export function rowValues(i) {
  return [
    i + 1, // id
    Math.round(((i * 9301 + 49297) % 233280) / 23.328) / 100, // price
    (i * 7919) % 500, // qty
    Math.round((((i * 104729) % 99991) / 99991) * 1e6) / 100, // total
    namePool[(i * 7) % NAME_POOL_SIZE], // customer
    CITIES[i % CITIES.length], // city
    CATEGORIES[(i * 3) % CATEGORIES.length], // category
    `order #${i + 1} — batch ${(i / 1000) | 0}`, // note (mostly unique)
    i % 3 === 0, // active
    ((i * 31) % 1000) / 10, // score
  ];
}

/**
 * Order-independent checksum: the sync and streaming readers must produce
 * the same one, or one of them is dropping/corrupting data.
 */
export function updateChecksum(acc, value) {
  if (typeof value === 'number') acc.numbers += value;
  else if (typeof value === 'string') acc.chars += value.length;
  else if (typeof value === 'boolean') acc.bools += value ? 1 : 0;
  acc.cells++;
  return acc;
}

export function newChecksum() {
  return { numbers: 0, chars: 0, bools: 0, cells: 0 };
}

export function checksumKey(acc) {
  return `${Math.round(acc.numbers * 100)}/${acc.chars}/${acc.bools}/${acc.cells}`;
}
