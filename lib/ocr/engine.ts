/**
 * Runs Tesseract with both models side by side. Shared by the site, the command
 * line, and the tests; they differ only in where the files come from and in what
 * kind of image Tesseract accepts there.
 */
import type { WorkerOptions } from 'tesseract.js';
import { mergeReadings, type MergedWord, type OcrWord } from './merge';

type Tesseract = Pick<typeof import('tesseract.js'), 'createWorker' | 'OEM'>;
type TesseractWorker = Awaited<ReturnType<Tesseract['createWorker']>>;

/** `page` lets Tesseract find columns and paragraphs; `block` suits one table cell. */
export type Layout = 'page' | 'block';

export interface OcrEngine {
  read: (image: HTMLCanvasElement, layout: Layout) => Promise<MergedWord[][]>;
  close: () => Promise<void>;
}

export interface EngineSetup {
  tesseract: Tesseract;
  options: (language: 'ind' | 'eng') => Partial<WorkerOptions>;
  /** How many images may be read at once. Each one costs two workers. */
  parallel: number;
  toImage?: (canvas: HTMLCanvasElement) => unknown;
}

const PAGE_SEGMENTATION: Record<Layout, string> = { page: '3', block: '6' };

export async function openEngine({ tesseract, options, parallel, toImage }: EngineSetup): Promise<OcrEngine> {
  const start = (language: 'ind' | 'eng') =>
    tesseract.createWorker([language], tesseract.OEM.LSTM_ONLY, {
      ...options(language),
      // Without a handler Tesseract also throws every rejection globally.
      errorHandler: () => {},
    });

  const starting = Array.from({ length: parallel }, () => [start('ind'), start('eng')]);
  const started = await Promise.allSettled(starting.flat());
  const failed = started.find((result) => result.status === 'rejected');
  if (failed) {
    for (const result of started) if (result.status === 'fulfilled') void result.value.terminate();
    throw failed.reason;
  }
  const pairs = await Promise.all(starting.map((pair) => Promise.all(pair)));
  const idle = [...pairs];
  const waiting: ((pair: TesseractWorker[]) => void)[] = [];

  return {
    async read(canvas, layout) {
      const pair = idle.pop() ?? (await new Promise<TesseractWorker[]>((resolve) => waiting.push(resolve)));
      try {
        const image = (await (toImage?.(canvas) ?? canvas)) as HTMLCanvasElement;
        const [ind, eng] = await Promise.all(pair.map((worker) => readWith(worker, image, layout)));
        return mergeReadings(ind, eng);
      } finally {
        const next = waiting.shift();
        if (next) next(pair);
        else idle.push(pair);
      }
    },
    async close() {
      await Promise.all(pairs.flat().map((worker) => worker.terminate()));
    },
  };
}

async function readWith(
  worker: TesseractWorker,
  image: HTMLCanvasElement,
  layout: Layout,
): Promise<OcrWord[][]> {
  await worker.setParameters({ tessedit_pageseg_mode: PAGE_SEGMENTATION[layout] as never });
  const { data } = await worker.recognize(image, {}, { blocks: true, text: false });

  return (data.blocks ?? []).flatMap((block) =>
    block.paragraphs.flatMap((paragraph) =>
      paragraph.lines.map(({ words, baseline, rowAttributes }) => {
        const slope = (baseline.y1 - baseline.y0) / Math.max(1, baseline.x1 - baseline.x0);
        return words.map(({ text, confidence, bbox }) => ({
          text,
          confidence,
          box: [bbox.x0, bbox.y0, bbox.x1, bbox.y1] as OcrWord['box'],
          baseline: baseline.y0 + slope * (bbox.x0 - baseline.x0),
          size: rowAttributes.rowHeight,
        }));
      }),
    ),
  );
}
