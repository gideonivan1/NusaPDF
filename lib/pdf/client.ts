'use client';

import * as Comlink from 'comlink';
import type { ErasedPage } from '@/lib/edit/erase/areas';
import type { RetypedPage } from '@/lib/edit/retype/pieces';
import type { EditAssets, InkedPage } from '@/lib/edit/write';
import { NusaError, type ErrorCode } from '@/lib/errors';
import type {
  CompressionLevel,
  CompressResult,
  EraseResult,
  ImageInput,
  ImagesToPdfOptions,
  MergeInput,
  PdfWorkerApi,
  Rotation,
  SplitOutput,
  TextLayer,
} from './worker';

export type { CompressionLevel, Rotation, SplitOutput, ImagesToPdfOptions, TextLayer };

let worker: Worker | null = null;
let api: Comlink.Remote<PdfWorkerApi> | null = null;

function getApi(): Comlink.Remote<PdfWorkerApi> {
  if (!api) {
    worker = new Worker(new URL('./worker.ts', import.meta.url), {
      type: 'module',
      name: 'nusapdf-engine',
    });
    api = Comlink.wrap<PdfWorkerApi>(worker);
  }
  return api;
}

/**
 * Terminates the engine mid-operation. pdf-lib has no cancellation hooks, so
 * killing the worker is the only way to honour the cancel button within the
 * one-second budget in PRD §13 US10. The next call spins up a fresh one.
 */
export function terminateEngine(): void {
  worker?.terminate();
  worker = null;
  api = null;
}

/**
 * The worker communicates failures as message strings (`E_ENCRYPTED`,
 * `E_CORRUPT:detail`) because Error subclasses do not survive structured
 * cloning. This puts them back into the typed error the UI expects.
 */
function rethrow(error: unknown): never {
  const message = error instanceof Error ? error.message : String(error);
  const [code, ...rest] = message.split(':');

  const known: ErrorCode[] = [
    'E_ENCRYPTED',
    'E_CORRUPT',
    'E_TOO_LARGE',
    'E_OOM',
    'E_UNSUPPORTED_TYPE',
    'E_CANCELED',
    'E_RETYPE',
    'E_UNKNOWN',
  ];

  if (known.includes(code as ErrorCode)) {
    throw new NusaError(code as ErrorCode, rest.join(':') || undefined);
  }
  if (/out of memory|allocation failed/i.test(message)) {
    throw new NusaError('E_OOM');
  }
  throw new NusaError('E_UNKNOWN', message);
}

export type ProgressCallback = (done: number, total: number) => void;

export async function mergePdfs(
  inputs: MergeInput[],
  onProgress?: ProgressCallback,
): Promise<Uint8Array> {
  try {
    return await getApi().merge(
      Comlink.transfer(
        inputs,
        inputs.map((input) => input.buffer),
      ),
      onProgress ? Comlink.proxy(onProgress) : undefined,
    );
  } catch (error) {
    rethrow(error);
  }
}

export async function splitPdf(
  buffer: ArrayBuffer,
  groups: number[][],
  baseName: string,
  rotations?: Rotation[],
  onProgress?: ProgressCallback,
): Promise<SplitOutput[]> {
  try {
    return await getApi().split(
      Comlink.transfer(buffer, [buffer]),
      groups,
      baseName,
      rotations,
      onProgress ? Comlink.proxy(onProgress) : undefined,
    );
  } catch (error) {
    rethrow(error);
  }
}

export async function compressPdf(
  buffer: ArrayBuffer,
  level: CompressionLevel,
  onProgress?: ProgressCallback,
): Promise<CompressResult> {
  try {
    return await getApi().compress(
      Comlink.transfer(buffer, [buffer]),
      level,
      onProgress ? Comlink.proxy(onProgress) : undefined,
    );
  } catch (error) {
    rethrow(error);
  }
}

export async function imagesToPdf(
  images: ImageInput[],
  options: ImagesToPdfOptions,
  onProgress?: ProgressCallback,
): Promise<Uint8Array> {
  try {
    return await getApi().imagesToPdf(
      Comlink.transfer(
        images,
        images.map((image) => image.buffer),
      ),
      options,
      onProgress ? Comlink.proxy(onProgress) : undefined,
    );
  } catch (error) {
    rethrow(error);
  }
}

export async function addTextLayer(
  buffer: ArrayBuffer,
  layers: TextLayer[],
  rotations?: Rotation[],
): Promise<Uint8Array> {
  try {
    return await getApi().addTextLayer(Comlink.transfer(buffer, [buffer]), layers, rotations);
  } catch (error) {
    rethrow(error);
  }
}

export async function editPdf(
  buffer: ArrayBuffer,
  pages: InkedPage[],
  assets: EditAssets,
  onProgress?: ProgressCallback,
): Promise<Uint8Array> {
  try {
    return await getApi().edit(
      Comlink.transfer(buffer, [buffer]),
      pages,
      assets,
      onProgress ? Comlink.proxy(onProgress) : undefined,
    );
  } catch (error) {
    rethrow(error);
  }
}

export async function erasePdf(
  buffer: ArrayBuffer,
  pages: ErasedPage[],
  pictures: Record<number, Uint8Array>,
  words: string[],
  onProgress?: ProgressCallback,
): Promise<EraseResult> {
  try {
    return await getApi().erase(
      Comlink.transfer(buffer, [buffer]),
      pages,
      pictures,
      words,
      onProgress ? Comlink.proxy(onProgress) : undefined,
    );
  } catch (error) {
    rethrow(error);
  }
}

export async function retypePdf(
  buffer: ArrayBuffer,
  pages: RetypedPage[],
  fonts: Record<string, Uint8Array>,
  onProgress?: ProgressCallback,
): Promise<Uint8Array> {
  try {
    return await getApi().retype(
      Comlink.transfer(buffer, [buffer]),
      pages,
      fonts,
      onProgress ? Comlink.proxy(onProgress) : undefined,
    );
  } catch (error) {
    rethrow(error);
  }
}

/** Which letters of a page can be replaced. The engine keeps the document until `forgetLetters`. */
export async function findLetters(key: string, file: File, index: number, letters: RetypedPage['take']): Promise<boolean[]> {
  try {
    const known = await getApi().findLetters(key, null, index, letters);
    if (known) return known;
    const buffer = await file.arrayBuffer();
    return (await getApi().findLetters(key, Comlink.transfer(buffer, [buffer]), index, letters)) ?? [];
  } catch (error) {
    rethrow(error);
  }
}

/** Does not start an engine that is not there. */
export function forgetLetters(): void {
  void api?.forgetLetters();
}

export async function countPdfPages(buffer: ArrayBuffer): Promise<number> {
  try {
    return await getApi().countPages(Comlink.transfer(buffer, [buffer]));
  } catch (error) {
    rethrow(error);
  }
}
