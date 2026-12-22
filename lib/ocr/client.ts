'use client';

import { NusaError, toErrorCode } from '@/lib/errors';
import type { TextLayer } from '@/lib/pdf/client';
import { getLoadedDocument } from '@/lib/pdf/render';
import { openEngine, type OcrEngine } from './engine';
import { isScanned, readScannedPage } from './read-page';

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

/**
 * Reads scanned pages on this device. The engine and its language models are
 * downloaded from our own origin; the pages themselves go nowhere.
 */
export async function recognizePages(
  jobs: OcrJob[],
  { signal, onProgress }: { signal: AbortSignal; onProgress: (done: number, label: string) => void },
): Promise<OcrResult> {
  onProgress(0, 'Memeriksa halaman…');
  const scanned: OcrJob[] = [];
  for (const job of jobs) {
    signal.throwIfAborted();
    const { doc, OPS } = await getLoadedDocument(job.id);
    if (await isScanned(await doc.getPage(job.pageIndex + 1), OPS)) scanned.push(job);
  }
  const skipped = jobs.length - scanned.length;
  if (scanned.length === 0) return { pages: [], skipped };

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

  try {
    const pages = await Promise.race([readAll(scanned, opening, parallel, signal, onProgress), cancelled]);
    return { pages, skipped };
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

async function readAll(
  jobs: OcrJob[],
  opening: Promise<OcrEngine>,
  parallel: number,
  signal: AbortSignal,
  onProgress: (done: number, label: string) => void,
): Promise<OcrPage[]> {
  const engine = await opening;
  const pages: OcrPage[] = [];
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
      const { doc } = await getLoadedDocument(job.id);
      const page = await doc.getPage(job.pageIndex + 1);
      const { lines } = await readScannedPage(page, {
        engine,
        rotation: job.rotation,
        createCanvas: (width, height) => Object.assign(document.createElement('canvas'), { width, height }),
        onProgress: (done, total) => {
          progress[index] = done / total;
          report();
        },
      });
      pages.push({ id: job.id, pageIndex: job.pageIndex, lines });
      finished++;
      report();
    }
  };
  await Promise.all(Array.from({ length: parallel }, readNext));
  return pages;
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
