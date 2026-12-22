/**
 * Runs the site's OCR tool from the command line.
 *
 *   npm run convert:ocr -- pindaian.pdf             -> pindaian_ocr.pdf + .txt
 *   npm run convert:ocr -- pindaian.pdf --pages 1-2
 *
 * In the text file table rows are tab-separated, and words the two models read
 * differently are marked `[?]`, because those are where most mistakes are.
 */
import { readFileSync, writeFileSync } from 'node:fs';
import { basename, extname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createCanvas } from '@napi-rs/canvas';
import { isScanned, readScannedPage } from '../lib/ocr/read-page.ts';
import { addTextLayer } from '../lib/pdf/worker.ts';
import { openNodeEngine } from './ocr-engine.mjs';

const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');

const args = process.argv.slice(2);
const pagesFlag = args.indexOf('--pages');
const range = pagesFlag >= 0 ? args.splice(pagesFlag, 2)[1] : null;
const [input] = args;
if (!input) {
  console.error('Pakai: npm run convert:ocr -- <berkas.pdf> [--pages 1-3]');
  process.exit(1);
}

const bytes = new Uint8Array(readFileSync(input));
const pdf = await pdfjs.getDocument({
  data: bytes.slice(),
  wasmUrl: fileURLToPath(new URL('../node_modules/pdfjs-dist/wasm/', import.meta.url)).replaceAll('\\', '/'),
}).promise;
const [from, to = from] = range ? range.split('-').map(Number) : [1, pdf.numPages];

const words = (line) => line.map((word) => (word.uncertain ? `${word.text}[?]` : word.text)).join(' ');
const engine = await openNodeEngine(2);
const layers = [];
const text = [];

for (let number = from; number <= Math.min(to, pdf.numPages); number++) {
  const page = await pdf.getPage(number);
  if (!(await isScanned(page, pdfjs.OPS))) {
    console.log(`  halaman ${number}: sudah berisi teks, dilewati`);
    continue;
  }

  const started = Date.now();
  const { blocks, lines, skew } = await readScannedPage(page, { engine, createCanvas });
  layers.push({ pageIndex: number - 1, lines });

  text.push(`===== Halaman ${number} =====`);
  for (const block of blocks) {
    if (block.kind === 'text') text.push(...block.lines.map(words));
    else text.push(...block.rows.map((row) => row.map((cell) => cell.map(words).join(' ')).join('\t')));
    text.push('');
  }
  const sizes = blocks.flatMap((b) => (b.kind === 'table' ? [`${b.rows.length} x ${b.rows[0].length}`] : []));
  console.log(
    `  halaman ${number}: miring ${skew.toFixed(2)}°, ` +
      (sizes.length > 0 ? `tabel ${sizes.join(' dan ')}, ` : 'tanpa tabel, ') +
      `${((Date.now() - started) / 1000).toFixed(1)} dtk`,
  );
}
await engine.close();

const target = resolve(`${basename(input, extname(input))}_ocr`);
writeFileSync(`${target}.pdf`, await addTextLayer(bytes.buffer, layers));
writeFileSync(`${target}.txt`, text.join('\n'), 'utf8');
const all = layers.flatMap((layer) => layer.lines.flat());
console.log(`  ${all.length} kata, ${all.filter((w) => w.uncertain).length} ditandai [?] -> ${target}.pdf dan .txt`);
