/**
 * Runtime-only access to node:fs. The import specifier is deliberately
 * non-static so browser bundlers (esbuild/vite/webpack) don't try to resolve
 * it at build time — the file-path convenience APIs (readWorkbook('a.xlsx'),
 * workbook.save(), StreamingWorkbookWriter.createFile) are Node/Bun/Deno
 * only, while every byte-based API works everywhere.
 */
import { EccellenteError } from '../errors.js';

const FS = 'node:fs';

export async function nodeFs(): Promise<typeof import('node:fs')> {
  try {
    return await import(/* @vite-ignore */ /* webpackIgnore: true */ `${FS}`);
  } catch {
    throw new EccellenteError(
      'File-path APIs need Node, Bun or Deno — in browsers, pass bytes (Uint8Array) instead',
    );
  }
}

export async function nodeFsPromises(): Promise<typeof import('node:fs/promises')> {
  try {
    return await import(/* @vite-ignore */ /* webpackIgnore: true */ `${FS}/promises`);
  } catch {
    throw new EccellenteError(
      'File-path APIs need Node, Bun or Deno — in browsers, pass bytes (Uint8Array) instead',
    );
  }
}
