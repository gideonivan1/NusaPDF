/**
 * Node side of the OCR trial: Tesseract with both models, read from node_modules
 * so nothing is downloaded and no page leaves the machine.
 */
import { fileURLToPath } from 'node:url';
import { createWorker, OEM } from 'tesseract.js';
import { mergeReadings } from '../lib/ocr/merge.ts';

const dataPath = (lang) =>
  fileURLToPath(new URL(`../node_modules/@tesseract.js-data/${lang}/4.0.0_best_int`, import.meta.url));

export async function openOcr() {
  const workers = await Promise.all(
    ['ind', 'eng'].map((lang) =>
      createWorker([lang], OEM.LSTM_ONLY, { langPath: dataPath(lang), cacheMethod: 'none', gzip: true }),
    ),
  );

  const read = async (worker, image) => {
    const { data } = await worker.recognize(image, {}, { blocks: true });
    return (data.blocks ?? []).flatMap((block) =>
      block.paragraphs.flatMap((paragraph) =>
        paragraph.lines.map((line) =>
          line.words.map(({ text, confidence, bbox }) => ({
            text,
            confidence,
            box: [bbox.x0, bbox.y0, bbox.x1, bbox.y1],
          })),
        ),
      ),
    );
  };

  return {
    /** `block` suits a table cell; `page` lets Tesseract find the layout. */
    mode: (kind) =>
      Promise.all(workers.map((w) => w.setParameters({ tessedit_pageseg_mode: kind === 'block' ? '6' : '3' }))),
    async read(image) {
      const [ind, eng] = await Promise.all(workers.map((worker) => read(worker, image)));
      return { ind, eng, merged: mergeReadings(ind, eng) };
    },
    close: () => Promise.all(workers.map((worker) => worker.terminate())),
  };
}
