/**
 * The site's OCR engine under Node: same code, with the language models read
 * from node_modules so nothing is downloaded and no page leaves the machine.
 */
import { fileURLToPath } from 'node:url';
import * as tesseract from 'tesseract.js';
import { openEngine } from '../lib/ocr/engine.ts';

export const openNodeEngine = (parallel = 1) =>
  openEngine({
    tesseract,
    parallel,
    options: (language) => ({
      langPath: fileURLToPath(
        new URL(`../node_modules/@tesseract.js-data/${language}/4.0.0_best_int`, import.meta.url),
      ),
      cacheMethod: 'none',
      gzip: true,
    }),
    toImage: (canvas) => canvas.encode('png'),
  });
