'use client';

import { NusaError, toErrorCode } from '@/lib/errors';
import type { TextLayer } from '@/lib/pdf/client';
import { getLoadedDocument } from '@/lib/pdf/render';
import { openEngine, type OcrEngine } from './engine';
import { isPictureOfPage, isScanned, readScannedPage, type ReadOptions } from './read-page';
import { measureScan, type ScanPage } from './scan-page';

/** Copied here by scripts/copy-pdf-worker.mjs. */
const ASSETS = '/tesseract';

export interface OcrJob {
  /** Id of an already-open document. */
  id: string;
  /** 0-indexed. */
  pageIndex: number;
  rotation: number;
}

export interface OcrPage extends TextLayer {
  id: string;
}

export interface OcrResult {
  pages: OcrPage[];
  /** Pages left alone because they already hold text. */
  skipped: number;
}

interface RunOptions {
  signal: AbortSignal;
  onProgress: (done: number, label: string) => void;
}

/**
 * Reads scanned pages on this device. The engine and its language models are
 * downloaded from our own origin; the pages themselves go nowhere.
 */
export async function recognizePages(jobs: OcrJob[], options: RunOptions): Promise<OcrResult> {
  options.onProgress(0, 'Memeriksa halaman…');
  const scanned: OcrJob[] = [];
  for (const job of jobs) {
    options.signal.throwIfAborted();
    const { doc, OPS } = await getLoadedDocument(job.id);
    if (await isScanned(await doc.getPage(job.pageIndex + 1), OPS)) scanned.push(job);
  }

  const pages = await readAll(scanned, options, async (job, reading) => {
    const { doc } = await getLoadedDocument(job.id);
    const { lines } = await readScannedPage(await doc.getPage(job.pageIndex + 1), { ...reading, rotation: job.rotation });
    return { id: job.id, pageIndex: job.pageIndex, lines };
  });
  return { pages, skipped: jobs.length - scanned.length };
}

/** Measures the scanned pages among `pageNumbers`, for PDF to Word to rebuild. */
export async function measureScans(id: string, pageNumbers: number[], options: RunOptions): Promise<ScanPage[]> {
  const { doc, OPS } = await getLoadedDocument(id);
  const scanned: number[] = [];
  for (const pageNumber of pageNumbers) {
    options.signal.throwIfAborted();
    if (await isPictureOfPage(await doc.getPage(pageNumber), OPS)) scanned.push(pageNumber);
  }
  return readAll(scanned, options, async (pageNumber, reading) => measureScan(await doc.getPage(pageNumber), OPS, reading));
}

/** Runs `read` over every job, two at a time where the device can take it. */
async function readAll<Job, Result>(
  jobs: Job[],
  { signal, onProgress }: RunOptions,
  read: (job: Job, reading: ReadOptions) => Promise<Result>,
): Promise<Result[]> {
  if (jobs.length === 0) return [];

  // Two workers per page read at once, each holding a model in memory.
  const cores = navigator.hardwareConcurrency ?? 2;
  const memory = (navigator as { deviceMemory?: number }).deviceMemory ?? 8;
  const parallel = cores >= 8 && memory >= 8 ? 2 : 1;

  onProgress(0, 'Menyiapkan mesin pembaca…');
  const opening = openBrowserEngine(parallel);

  // Terminated workers never answer, so cancelling has to end the wait itself.
  const cancelled = new Promise<never>((_, reject) => {
    signal.addEventListener('abort', () => reject(new NusaError('E_CANCELED')), { once: true });
  });

  const work = async () => {
    const engine = await opening;
    const results: Result[] = [];
    const progress = jobs.map(() => 0);
    let finished = 0;
    const report = () => {
      const done = progress.reduce((sum, value) => sum + value, 0) / jobs.length;
      onProgress(done, `Membaca halaman ${Math.min(finished + 1, jobs.length)} dari ${jobs.length}…`);
    };
    report();

    const queue = jobs.entries();
    const readNext = async () => {
      for (const [index, job] of queue) {
        signal.throwIfAborted();
        results[index] = await read(job, {
          engine,
          createCanvas: (width, height) => Object.assign(document.createElement('canvas'), { width, height }),
          onProgress: (done, total) => {
            progress[index] = done / total;
            report();
          },
        });
        finished++;
        report();
      }
    };
    await Promise.all(Array.from({ length: parallel }, readNext));
    return results;
  };

  try {
    return await Promise.race([work(), cancelled]);
  } catch (error) {
    if (error instanceof NusaError) throw error;
    // Tesseract rejects with bare strings, and a crashed module says "Aborted",
    // which must not be mistaken for the user pressing cancel.
    const code = toErrorCode(error);
    throw new NusaError(code === 'E_CANCELED' ? 'E_OOM' : code, String((error as Error)?.message ?? error));
  } finally {
    void opening.then((engine) => engine.close()).catch(() => {});
  }
}

async function openBrowserEngine(parallel: number): Promise<OcrEngine> {
  try {
    const tesseract = await import('tesseract.js');
    return await openEngine({
      tesseract,
      parallel,
      options: () => ({
        workerPath: `${ASSETS}/worker.min.js`,
        corePath: ASSETS,
        langPath: ASSETS,
        workerBlobURL: false,
        // The browser's own HTTP cache already keeps the files.
        cacheMethod: 'none',
        gzip: true,
      }),
    });
  } catch (error) {
    throw new NusaError('E_OCR_LOAD', String((error as Error)?.message ?? error));
  }
}
