/**
 * Streaming access to zip entries via fflate's sequential Unzip: compressed
 * chunks in, decompressed chunks of a single entry out. Memory stays
 * O(chunk), not O(entry).
 */
import { Unzip, UnzipInflate } from 'fflate';
import { nodeFs } from '../utils/nodeFs.js';

/** A re-openable source of compressed bytes (file or in-memory buffer). */
export type ChunkSource = () => AsyncIterable<Uint8Array>;

export function bytesSource(data: Uint8Array, chunkSize = 512 * 1024): ChunkSource {
  return async function* () {
    for (let off = 0; off < data.byteLength; off += chunkSize) {
      yield data.subarray(off, Math.min(off + chunkSize, data.byteLength));
    }
  };
}

export function fileSource(path: string): ChunkSource {
  return async function* () {
    const { createReadStream } = await nodeFs();
    for await (const chunk of createReadStream(path)) {
      yield chunk as Uint8Array;
    }
  };
}

/** Stream one entry's decompressed bytes; stops reading once it is done. */
export async function* streamZipEntry(
  source: ChunkSource,
  entryName: string,
): AsyncGenerator<Uint8Array> {
  const out: Uint8Array[] = [];
  let found = false;
  let done = false;
  let error: Error | undefined;

  const unzip = new Unzip();
  unzip.register(UnzipInflate);
  unzip.onfile = (file) => {
    if (file.name !== entryName) return;
    found = true;
    file.ondata = (err, data, final) => {
      if (err) error = err;
      else out.push(data);
      if (final) done = true;
    };
    file.start();
  };

  for await (const chunk of source()) {
    unzip.push(chunk);
    if (error) throw error;
    if (out.length > 0) {
      yield* out;
      out.length = 0;
    }
    if (done) return;
  }
  unzip.push(new Uint8Array(0), true);
  if (error) throw error;
  yield* out;
  if (!found) {
    throw new Error(`Package has no part "${entryName}"`);
  }
}

/** One pass over the zip collecting the (small) entries a predicate selects. */
export async function collectZipEntries(
  source: ChunkSource,
  wanted: (name: string) => boolean,
): Promise<Map<string, Uint8Array>> {
  const parts = new Map<string, Uint8Array>();
  let error: Error | undefined;

  const unzip = new Unzip();
  unzip.register(UnzipInflate);
  unzip.onfile = (file) => {
    if (!wanted(file.name)) return;
    const chunks: Uint8Array[] = [];
    file.ondata = (err, data, final) => {
      if (err) {
        error = err;
        return;
      }
      chunks.push(data);
      if (final) parts.set(file.name, concat(chunks));
    };
    file.start();
  };

  for await (const chunk of source()) {
    unzip.push(chunk);
    if (error) throw error;
  }
  unzip.push(new Uint8Array(0), true);
  if (error) throw error;
  return parts;
}

function concat(chunks: Uint8Array[]): Uint8Array {
  if (chunks.length === 1) return chunks[0]!;
  let total = 0;
  for (const c of chunks) total += c.byteLength;
  const out = new Uint8Array(total);
  let off = 0;
  for (const c of chunks) {
    out.set(c, off);
    off += c.byteLength;
  }
  return out;
}
