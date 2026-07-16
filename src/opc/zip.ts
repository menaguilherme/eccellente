import { unzipSync, zipSync } from 'fflate';

export function readArchive(data: Uint8Array): Map<string, Uint8Array> {
  let entries: Record<string, Uint8Array>;
  try {
    entries = unzipSync(data);
  } catch (err) {
    throw new Error(`Not a valid xlsx/xlsm file: ${(err as Error).message}`);
  }
  const parts = new Map<string, Uint8Array>();
  for (const [name, content] of Object.entries(entries)) {
    if (name.endsWith('/')) continue; // directory entries
    parts.set(name, content);
  }
  return parts;
}

export function writeArchive(parts: Map<string, Uint8Array>): Uint8Array {
  return zipSync(Object.fromEntries(parts));
}
