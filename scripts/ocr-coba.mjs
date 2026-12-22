/**
 * Tries OCR on a scanned PDF from the terminal. A trial, not yet a site feature.
 *
 *   npm run ocr:coba -- pindaian.pdf                -> pindaian.ocr.txt
 *   npm run ocr:coba -- pindaian.pdf --pages 1-2
 *
 * Table rows come out tab-separated. Words the two models read differently are
 * marked `[?]`, because those are where most of the mistakes are.
 */
import { readFileSync, writeFileSync } from 'node:fs';
import { basename, extname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createCanvas } from '@napi-rs/canvas';
import { detectGrid, detectSkew, toGray } from '../lib/ocr/grid.ts';
import { openOcr } from './ocr-engine.mjs';

const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');

const args = process.argv.slice(2);
const pagesFlag = args.indexOf('--pages');
const range = pagesFlag >= 0 ? args.splice(pagesFlag, 2)[1] : null;
const [input] = args;
if (!input) {
  console.error('Pakai: npm run ocr:coba -- <berkas.pdf> [--pages 1-3]');
  process.exit(1);
}

const pdf = await pdfjs.getDocument({
  data: new Uint8Array(readFileSync(input)),
  wasmUrl: fileURLToPath(new URL('../node_modules/pdfjs-dist/wasm/', import.meta.url)).replaceAll('\\', '/'),
}).promise;

const [from, to] = range ? range.split('-').map(Number) : [1, pdf.numPages];
const DPI = 300;
const INSET = 6; // Keeps the rules themselves out of the cell.
const PADDING = 20; // Tesseract misses letters that touch the image edge.

const blank = (width, height) => {
  const canvas = createCanvas(Math.ceil(width), Math.ceil(height));
  const context = canvas.getContext('2d');
  context.fillStyle = '#fff';
  context.fillRect(0, 0, canvas.width, canvas.height);
  return { canvas, context };
};
const grayOf = ({ canvas, context }) =>
  toGray(context.getImageData(0, 0, canvas.width, canvas.height).data, canvas.width, canvas.height);

async function straightPage(number) {
  const page = await pdf.getPage(number);
  const viewport = page.getViewport({ scale: DPI / 72 });
  const raw = blank(viewport.width, viewport.height);
  await page.render({ canvas: raw.canvas, canvasContext: raw.context, viewport }).promise;

  const skew = detectSkew(grayOf(raw));
  const { width, height } = raw.canvas;
  const straight = blank(width, height);
  straight.context.translate(width / 2, height / 2);
  straight.context.rotate((-skew * Math.PI) / 180);
  straight.context.drawImage(raw.canvas, -width / 2, -height / 2);
  straight.context.resetTransform();
  return { ...straight, skew };
}

let words = 0;
let doubtful = 0;
const toText = (lines) =>
  lines.map((line) =>
    line
      .map((word) => {
        words++;
        if (word.uncertain) doubtful++;
        return word.uncertain ? `${word.text}[?]` : word.text;
      })
      .join(' '),
  );

const ocr = await openOcr();
const output = [];
for (let number = from; number <= Math.min(to || from, pdf.numPages); number++) {
  const started = Date.now();
  const { canvas, context, skew } = await straightPage(number);
  const grid = detectGrid(grayOf({ canvas, context }));
  const table = [];

  if (grid) {
    await ocr.mode('block');
    const { rows, columns } = grid;
    for (let r = 0; r + 1 < rows.length; r++) {
      const cells = [];
      for (let c = 0; c + 1 < columns.length; c++) {
        const width = columns[c + 1] - columns[c] - INSET * 2;
        const height = rows[r + 1] - rows[r] - INSET * 2;
        if (width < 8 || height < 8) {
          cells.push('');
          continue;
        }
        const cell = blank(width + PADDING * 2, height + PADDING * 2);
        cell.context.drawImage(canvas, columns[c] + INSET, rows[r] + INSET, width, height, PADDING, PADDING, width, height);
        cells.push(toText((await ocr.read(await cell.canvas.encode('png'))).merged).join(' '));
      }
      table.push(cells.join('\t'));
    }
    // Whatever surrounds the table is read as ordinary text.
    context.fillStyle = '#fff';
    context.fillRect(columns[0] - 12, rows[0] - 12, columns.at(-1) - columns[0] + 24, rows.at(-1) - rows[0] + 24);
  }

  await ocr.mode('page');
  const text = toText((await ocr.read(await canvas.encode('png'))).merged);
  output.push(`===== Halaman ${number} =====`, ...text, ...table, '');
  console.log(
    `  halaman ${number}: miring ${skew.toFixed(2)}°, ` +
      (grid ? `tabel ${grid.rows.length - 1} x ${grid.columns.length - 1}, ` : 'tanpa tabel, ') +
      `${((Date.now() - started) / 1000).toFixed(1)} dtk`,
  );
}
await ocr.close();

const target = resolve(`${basename(input, extname(input))}.ocr.txt`);
writeFileSync(target, output.join('\n'), 'utf8');
console.log(`  ${words} kata, ${doubtful} ditandai [?] -> ${target}`);
