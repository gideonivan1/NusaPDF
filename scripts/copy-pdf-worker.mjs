// pdfjs-dist ships its parser as a separate worker bundle. Rather than relying
// on bundler-specific `new URL(..., import.meta.url)` handling, we copy the
// worker into /public and load it from a stable, absolute path. This keeps the
// setup identical across dev (Turbopack), production builds, and Vercel.
//
// The copy also carries a polyfill, which is the whole reason this is a build
// step rather than a plain static asset — see below.
import { copyFile, mkdir, readFile, writeFile } from 'node:fs/promises';
import { basename, dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const source = resolve(root, 'node_modules/pdfjs-dist/build/pdf.worker.min.mjs');
const polyfillPath = resolve(root, 'lib/pdf/uint8-polyfill.js');
const target = resolve(root, 'public/pdf.worker.min.mjs');

/**
 * pdf.js computes a document fingerprint with `Uint8Array.prototype.toHex()`
 * inside the worker while opening any PDF. That method arrived in Chrome ~140,
 * so on older-but-current browsers every file failed with "n.toHex is not a
 * function" — reported from Chrome 133 on Android 9.
 *
 * The polyfill has to live *inside* the worker: it runs in its own global
 * scope, so installing it on the main thread does nothing for it. Prepending
 * keeps one copy of the polyfill source shared with the main-thread import.
 */
const [worker, polyfill] = await Promise.all([
  readFile(source, 'utf8'),
  readFile(polyfillPath, 'utf8'),
]);

const banner = `/* NusaPDF: polyfill Uint8Array hex/base64 untuk peramban < Chrome 140.
   Disuntikkan oleh scripts/copy-pdf-worker.mjs — jangan sunting berkas ini. */\n`;

await mkdir(dirname(target), { recursive: true });
await writeFile(target, banner + polyfill + '\n' + worker, 'utf8');

/**
 * Decoders for the two image formats pdf.js does not decode in plain JS. Without
 * them it drops the image and carries on: scanners store text as JBIG2, so a
 * scanned page came out as an empty table with no error anywhere. The `_nowasm`
 * builds are what pdf.js falls back to where WebAssembly is unavailable.
 */
const decoders = [
  'jbig2.wasm',
  'jbig2_nowasm_fallback.js',
  'openjpeg.wasm',
  'openjpeg_nowasm_fallback.js',
  'LICENSE_JBIG2',
  'LICENSE_OPENJPEG',
  'LICENSE_PDFJS_JBIG2',
  'LICENSE_PDFJS_OPENJPEG',
];
const decoderTarget = resolve(root, 'public/pdfjs-wasm');

await mkdir(decoderTarget, { recursive: true });
await Promise.all(
  decoders.map((name) =>
    copyFile(resolve(root, 'node_modules/pdfjs-dist/wasm', name), resolve(decoderTarget, name)),
  ),
);

/**
 * The OCR engine and its two language models. Tesseract.js fetches these from a
 * public CDN unless told otherwise; serving them ourselves means using the tool
 * tells no third party anything. The browser loads one of the three cores,
 * depending on which WebAssembly instructions it supports.
 */
const ocrTarget = resolve(root, 'public/tesseract');
const ocrFiles = [
  ['tesseract.js/dist/worker.min.js'],
  ['tesseract.js/dist/worker.min.js.LICENSE.txt'],
  ['tesseract.js/LICENSE.md', 'LICENSE_TESSERACT_JS.md'],
  ['tesseract.js-core/LICENSE', 'LICENSE_TESSERACT_CORE'],
  ['tesseract.js-core/tesseract-core-lstm.wasm.js'],
  ['tesseract.js-core/tesseract-core-simd-lstm.wasm.js'],
  ['tesseract.js-core/tesseract-core-relaxedsimd-lstm.wasm.js'],
  ['@tesseract.js-data/ind/4.0.0_best_int/ind.traineddata.gz'],
  ['@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz'],
];

await mkdir(ocrTarget, { recursive: true });
await Promise.all(
  ocrFiles.map(([from, name = basename(from)]) =>
    copyFile(resolve(root, 'node_modules', from), resolve(ocrTarget, name)),
  ),
);

const kb = (text) => `${(Buffer.byteLength(text) / 1024).toFixed(0)} KB`;
console.log(
  `[nusapdf] pdf.worker.min.mjs -> public/ (worker ${kb(worker)} + polyfill ${kb(polyfill)})`,
);
console.log('[nusapdf] dekoder JBIG2 & JPEG 2000 -> public/pdfjs-wasm/');
console.log('[nusapdf] mesin OCR (ind + eng) -> public/tesseract/');
