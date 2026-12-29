'use client';

// Side-effect import: installs Uint8Array.toBase64/fromBase64, which pdf.js
// uses on the main thread and Chrome below ~140 does not have. Must come before
// pdf.js is loaded. The worker gets the same polyfill prepended at copy time.
import './uint8-polyfill';
import type { PDFDocumentLoadingTask, PDFDocumentProxy } from 'pdfjs-dist';
import type { Area } from '@/lib/edit/erase/pictures';
import type { PageGeometry } from '@/lib/edit/geometry';
import { NusaError } from '@/lib/errors';
import { uprightRotation, withoutControls } from './page-content';

/**
 * Rendering strategy (PRD §11 tradeoff, recorded here because it is not obvious):
 *
 * pdf.js already offloads *parsing* — the genuinely expensive part — to its own
 * bundled worker. Rasterisation needs a canvas and is GPU-accelerated, so it
 * stays on the calling thread but is driven one page at a time with an `await`
 * between pages, which yields to the event loop and keeps interaction alive.
 *
 * The operations that would actually freeze the UI (pdf-lib document surgery on
 * multi-hundred-page files) run in our own Comlink worker instead — see
 * `lib/pdf/client.ts`.
 */

/**
 * pdf.js touches DOM globals (`DOMMatrix`, `ImageData`) at module-evaluation
 * time, which crashes Next's prerender pass even inside a client component.
 * Importing it lazily keeps it out of the server bundle entirely; the promise
 * is memoised so the module still evaluates only once per tab.
 */
let pdfjsPromise: Promise<typeof import('pdfjs-dist')> | null = null;

function loadPdfjs(): Promise<typeof import('pdfjs-dist')> {
  pdfjsPromise ??= import('pdfjs-dist').then((pdfjs) => {
    pdfjs.GlobalWorkerOptions.workerSrc = '/pdf.worker.min.mjs';
    return pdfjs;
  });
  return pdfjsPromise;
}

export interface DocumentInfo {
  pageCount: number;
  /** false => scanned document => AI PDF must reject with E_SCANNED_NO_TEXT. */
  hasTextLayer: boolean;
  /** Intrinsic size of page 1 at scale 1, used to pick thumbnail dimensions. */
  firstPageAspect: number;
}

interface CachedDocument {
  doc: PDFDocumentProxy;
  /** In pdfjs v6 only the loading task can tear the parser worker down. */
  task: PDFDocumentLoadingTask;
}

const documentCache = new Map<string, CachedDocument>();

/**
 * pdf.js takes ownership of (and detaches) the buffer it is handed, so every
 * caller gets its own copy. Losing the original would break re-processing.
 */
function cloneBuffer(buffer: ArrayBuffer): Uint8Array {
  return new Uint8Array(buffer.slice(0));
}

export async function openDocument(id: string, file: File): Promise<DocumentInfo> {
  const existing = documentCache.get(id);
  if (existing) {
    const page = await existing.doc.getPage(1);
    const viewport = page.getViewport({ scale: 1 });
    return {
      pageCount: existing.doc.numPages,
      hasTextLayer: await detectTextLayer(existing.doc),
      firstPageAspect: viewport.width / viewport.height,
    };
  }

  const { getDocument } = await loadPdfjs();
  const buffer = await file.arrayBuffer();

  const task = getDocument({
    data: cloneBuffer(buffer),
    // Keeping these off avoids network fetches for standard fonts and keeps
    // the "nothing leaves your device" promise literally true.
    disableAutoFetch: true,
    disableStream: true,
    // JBIG2 and JPEG 2000 decoders, served from our own origin and fetched only
    // when a document uses them. Without these pdf.js silently drops the image,
    // which on a scanned page is the text itself.
    wasmUrl: '/pdfjs-wasm/',
  });

  let doc: PDFDocumentProxy;
  try {
    doc = await task.promise;
  } catch (error) {
    const name = (error as { name?: string })?.name;
    if (name === 'PasswordException') throw new NusaError('E_ENCRYPTED');
    if (name === 'InvalidPDFException') throw new NusaError('E_CORRUPT');
    throw new NusaError('E_CORRUPT', (error as Error)?.message);
  }

  documentCache.set(id, { doc, task });

  const page = await doc.getPage(1);
  const viewport = page.getViewport({ scale: 1 });

  return {
    pageCount: doc.numPages,
    hasTextLayer: await detectTextLayer(doc),
    firstPageAspect: viewport.width / viewport.height,
  };
}

/**
 * Samples up to three pages. A single blank page at the front is common in
 * scanned reports, so checking only page 1 produces false negatives.
 */
async function detectTextLayer(doc: PDFDocumentProxy): Promise<boolean> {
  const samples = [1, Math.ceil(doc.numPages / 2), doc.numPages].filter(
    (p, i, arr) => p >= 1 && p <= doc.numPages && arr.indexOf(p) === i,
  );

  for (const pageNumber of samples) {
    const page = await doc.getPage(pageNumber);
    const text = await page.getTextContent();
    const characters = text.items.reduce(
      (sum, item) => sum + ('str' in item ? item.str.trim().length : 0),
      0,
    );
    if (characters > 20) return true;
  }

  return false;
}

/** Size and position of a page, for what is to be drawn onto it. */
export async function pageGeometry(id: string, pageNumber: number): Promise<PageGeometry> {
  const cached = documentCache.get(id);
  if (!cached) throw new NusaError('E_UNKNOWN', `Dokumen ${id} belum dimuat`);
  const page = await cached.doc.getPage(pageNumber);
  const { width, height } = page.getViewport({ scale: 1 });
  return { view: [...page.view], rotate: page.rotate, userUnit: page.userUnit, width, height };
}

export interface RenderOptions {
  /** CSS-pixel width of the output. Height follows the page aspect ratio. */
  width: number;
  /** 0 | 90 | 180 | 270 — applied on top of the page's intrinsic rotation. */
  rotation?: number;
  signal?: AbortSignal;
  /** Lines to leave out, by their place among the instructions that show text. */
  without?: LeftOut;
}

export interface LeftOut {
  ops: ReadonlySet<number>;
  /** Those of them that something else stands after, so they must still move the pen. */
  leads: ReadonlySet<number>;
}

/** What `page.render` is to be told to leave some text out. */
function leavingOut({ ops, leads }: LeftOut, context: CanvasRenderingContext2D, OPS: Record<string, number>, listOf: () => { fnArray: number[] } | undefined): (index: number) => boolean {
  const shows = new Set([OPS.showText, OPS.showSpacedText, OPS.nextLineShowText, OPS.nextLineSetSpacingShowText]);
  let hushed = false;
  for (const key of ['fillText', 'strokeText', 'fill', 'stroke'] as const) {
    const paint = (context[key] as (...args: unknown[]) => void).bind(context);
    (context as unknown as Record<string, unknown>)[key] = (...args: unknown[]) => {
      if (!hushed) paint(...args);
    };
  }
  let [count, next] = [0, 0];
  let current = -1;
  return (index) => {
    const list = listOf()?.fnArray;
    if (!list) return true;
    for (; next <= index; next++) if (shows.has(list[next])) current = count++;
    const out = shows.has(list[index]) && ops.has(current);
    hushed = out && leads.has(current);
    return !out || hushed;
  };
}

/** Renders one page to a canvas and returns it as a blob. */
export async function renderPage(
  id: string,
  pageNumber: number,
  options: RenderOptions,
): Promise<Blob> {
  const cached = documentCache.get(id);
  if (!cached) throw new NusaError('E_UNKNOWN', `Dokumen ${id} belum dimuat`);
  const { doc } = cached;

  options.signal?.throwIfAborted();

  const page = await doc.getPage(pageNumber);
  const base = page.getViewport({ scale: 1, rotation: options.rotation });
  const scale = options.width / base.width;
  const viewport = page.getViewport({ scale, rotation: options.rotation });

  // Cap the device pixel ratio: thumbnails at 3x on a phone burn memory for no
  // visible gain, and OOM on large documents is a real failure mode (PRD R6).
  const dpr = Math.min(globalThis.devicePixelRatio ?? 1, 2);

  const canvas = document.createElement('canvas');
  canvas.width = Math.floor(viewport.width * dpr);
  canvas.height = Math.floor(viewport.height * dpr);

  const context = canvas.getContext('2d', { alpha: false });
  if (!context) throw new NusaError('E_UNKNOWN', 'Canvas 2D tidak tersedia');

  context.scale(dpr, dpr);
  // Pages without their own background paint transparent; the warm canvas
  // colour would bleed through and make thumbnails look tinted.
  context.fillStyle = '#ffffff';
  context.fillRect(0, 0, viewport.width, viewport.height);

  const { without } = options;
  const { OPS } = await loadPdfjs();
  const operationsFilter = without && without.ops.size > 0 ? leavingOut(without, context, OPS as unknown as Record<string, number>, () => list()) : undefined;
  const task = page.render({ canvas, canvasContext: context, viewport, operationsFilter });
  // The list that is drawn from is not the one `getOperatorList` gives: pdf.js joins some of it up.
  const list = () => (task as unknown as { _internalRenderTask?: { operatorList?: { fnArray: number[] } } })._internalRenderTask?.operatorList;

  options.signal?.addEventListener('abort', () => task.cancel(), { once: true });

  try {
    await task.promise;
  } catch (error) {
    if ((error as { name?: string })?.name === 'RenderingCancelledException') {
      throw new NusaError('E_CANCELED');
    }
    throw error;
  }

  const blob = await new Promise<Blob | null>((resolve) =>
    canvas.toBlob(resolve, 'image/jpeg', 0.82),
  );

  // Release the backing store immediately rather than waiting for GC.
  canvas.width = 0;
  canvas.height = 0;

  if (!blob) throw new NusaError('E_OOM', 'Gagal membuat gambar halaman');
  return blob;
}

export interface PdfToImageOptions {
  format: 'image/jpeg' | 'image/png';
  /** 1 = 72dpi baseline. 2 ≈ 144dpi, the default for readable exports. */
  scale: number;
  quality: number;
  /** Extra rotation per page, parallel to `pageNumbers`. */
  rotations?: number[];
  signal?: AbortSignal;
  onProgress?: (done: number, total: number) => void;
}

/** Renders the given 1-indexed pages to image blobs, yielding between pages. */
export async function pagesToImages(
  id: string,
  pageNumbers: number[],
  options: PdfToImageOptions,
): Promise<{ pageNumber: number; blob: Blob }[]> {
  const cached = documentCache.get(id);
  if (!cached) throw new NusaError('E_UNKNOWN', `Dokumen ${id} belum dimuat`);
  const { doc } = cached;

  const results: { pageNumber: number; blob: Blob }[] = [];
  const dpr = 1; // Export resolution is driven by `scale`, not the screen.

  for (const [index, pageNumber] of pageNumbers.entries()) {
    options.signal?.throwIfAborted();

    const page = await doc.getPage(pageNumber);
    const viewport = page.getViewport({
      scale: options.scale,
      // pdf.js replaces the page's own rotation with this value, so add to it.
      rotation: (page.rotate + (options.rotations?.[index] ?? 0)) % 360,
    });

    const canvas = document.createElement('canvas');
    canvas.width = Math.floor(viewport.width * dpr);
    canvas.height = Math.floor(viewport.height * dpr);

    const context = canvas.getContext('2d', { alpha: options.format === 'image/png' });
    if (!context) throw new NusaError('E_UNKNOWN', 'Canvas 2D tidak tersedia');

    if (options.format === 'image/jpeg') {
      context.fillStyle = '#ffffff';
      context.fillRect(0, 0, canvas.width, canvas.height);
    }

    try {
      await page.render({ canvas, canvasContext: context, viewport }).promise;
    } catch {
      canvas.width = 0;
      canvas.height = 0;
      throw new NusaError('E_OOM', `Gagal merender halaman ${pageNumber}`);
    }

    const blob = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob(resolve, options.format, options.quality),
    );

    canvas.width = 0;
    canvas.height = 0;

    if (!blob) throw new NusaError('E_OOM', `Gagal mengekspor halaman ${pageNumber}`);
    results.push({ pageNumber, blob });

    options.onProgress?.(index + 1, pageNumbers.length);

    // Hand the event loop back so the progress bar actually paints.
    await new Promise((resolve) => setTimeout(resolve, 0));
  }

  return results;
}

/* ==========================================================================
   Text extraction — feeds PDF to Word and PDF to Excel
   ========================================================================== */

interface PositionedItem {
  text: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

async function readItems(id: string, pageNumber: number): Promise<PositionedItem[]> {
  const cached = documentCache.get(id);
  if (!cached) throw new NusaError('E_UNKNOWN', `Dokumen ${id} belum dimuat`);

  const page = await cached.doc.getPage(pageNumber);
  const viewport = page.getViewport({ scale: 1, rotation: await uprightRotation(page) });
  const content = await page.getTextContent();

  const items: PositionedItem[] = [];

  for (const item of content.items) {
    if (!('str' in item) || item.str.trim() === '') continue;
    // transform = [scaleX, skewX, skewY, scaleY, translateX, translateY]
    const [, , skewY, scaleY, left, bottom] = item.transform as number[];
    const [x, down] = viewport.convertToViewportPoint(left, bottom);
    items.push({
      text: withoutControls(item.str),
      x,
      // Counted upwards, as in the file.
      y: -down,
      // pdf.js measures each fragment for us, which beats estimating from
      // character count when detecting the gaps that separate words.
      width: typeof item.width === 'number' ? item.width : item.str.length * 5,
      height: Math.hypot(skewY, scaleY) || 10,
    });
  }

  return items;
}

/** Groups items sharing a baseline into lines, ordered top-to-bottom. */
function toLines(items: PositionedItem[]): PositionedItem[][] {
  if (items.length === 0) return [];

  const tolerance = Math.max(2, median(items.map((item) => item.height)) * 0.5);
  const sorted = [...items].sort((a, b) => b.y - a.y || a.x - b.x);

  const lines: PositionedItem[][] = [];
  let current: PositionedItem[] = [sorted[0]];

  for (const item of sorted.slice(1)) {
    if (Math.abs(item.y - current[0].y) <= tolerance) current.push(item);
    else {
      lines.push(current.sort((a, b) => a.x - b.x));
      current = [item];
    }
  }

  lines.push(current.sort((a, b) => a.x - b.x));
  return lines;
}

function median(values: number[]): number {
  if (values.length === 0) return 10;
  const sorted = [...values].sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)];
}

/**
 * Reconstructs a page as a grid of cells.
 *
 * Column boundaries are inferred by clustering the left edge of every fragment
 * on the page: aligned text implies a column. This handles ruled and
 * space-aligned tables well; free-flowing prose degrades into one wide column,
 * which is the honest outcome rather than a wrong one.
 */
export async function extractTable(id: string, pageNumber: number): Promise<string[][]> {
  const items = await readItems(id, pageNumber);
  const lines = toLines(items);
  if (lines.length === 0) return [];

  const tolerance = Math.max(6, median(items.map((item) => item.height)) * 0.8);

  const anchors: number[] = [];
  for (const x of items.map((item) => item.x).sort((a, b) => a - b)) {
    if (anchors.length === 0 || x - anchors[anchors.length - 1] > tolerance) anchors.push(x);
  }

  return lines.map((line) => {
    const row: string[] = Array.from({ length: anchors.length }, () => '');

    for (const item of line) {
      let column = 0;
      let closest = Number.POSITIVE_INFINITY;

      for (const [index, anchor] of anchors.entries()) {
        const distance = Math.abs(item.x - anchor);
        if (distance < closest) {
          closest = distance;
          column = index;
        }
      }

      row[column] = row[column] ? `${row[column]} ${item.text.trim()}` : item.text.trim();
    }

    return row.map((cell) => cell.replace(/\s+/g, ' ').trim());
  });
}

/**
 * The already-open pdf.js document and its operator table, for the converters
 * that need more than text — PDF to Word reads vector drawing and image
 * placement straight from the operator list.
 */
export async function getLoadedDocument(id: string) {
  const cached = documentCache.get(id);
  if (!cached) throw new NusaError('E_UNKNOWN', `Dokumen ${id} belum dimuat`);
  const pdfjs = await loadPdfjs();
  return { doc: cached.doc, OPS: pdfjs.OPS as unknown as Record<string, number> };
}

/** Opens a file only just made, for as long as `use` takes. */
export async function withDocument<T>(bytes: Uint8Array, use: (doc: PDFDocumentProxy, OPS: Record<string, number>) => Promise<T>): Promise<T> {
  const { getDocument, OPS } = await loadPdfjs();
  const task = getDocument({ data: bytes.slice(), wasmUrl: '/pdfjs-wasm/' });
  try {
    return await use(await task.promise, OPS as unknown as Record<string, number>);
  } finally {
    void task.destroy();
  }
}

/** A whole page as a JPEG, not turned and without its comments, with some areas painted over. */
export async function pictureOfPage(doc: PDFDocumentProxy, pageNumber: number, areas: Area[]): Promise<Uint8Array> {
  const page = await doc.getPage(pageNumber);
  const [x0, y0, x1, y1] = page.view;
  const longest = Math.max(x1 - x0, y1 - y0) * page.userUnit;
  // 300 dots to the inch, like a scan, unless the sheet is a very large one.
  const viewport = page.getViewport({ scale: Math.min(300 / 72, 5000 / longest), rotation: 0 });

  const canvas = document.createElement('canvas');
  canvas.width = Math.round(viewport.width);
  canvas.height = Math.round(viewport.height);
  const context = canvas.getContext('2d', { alpha: false });
  if (!context) throw new NusaError('E_UNKNOWN', 'Canvas 2D tidak tersedia');
  context.fillStyle = '#ffffff';
  context.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvas, canvasContext: context, viewport, annotationMode: 0 }).promise;

  context.resetTransform();
  const [across, down] = [canvas.width / (x1 - x0), canvas.height / (y1 - y0)];
  for (const area of areas) {
    // Outwards to whole pixels, or a shade of what was there would stay at the edge.
    const [left, top] = [Math.floor((area.x0 - x0) * across), Math.floor((y1 - area.y1) * down)];
    context.fillStyle = area.color;
    context.fillRect(left, top, Math.ceil((area.x1 - x0) * across) - left, Math.ceil((y1 - area.y0) * down) - top);
  }
  const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/jpeg', 0.9));
  canvas.width = 0;
  canvas.height = 0;
  if (!blob) throw new NusaError('E_OOM', 'Gagal membuat gambar halaman');
  return new Uint8Array(await blob.arrayBuffer());
}

export function closeDocument(id: string): void {
  const cached = documentCache.get(id);
  if (!cached) return;
  // Destroying the loading task also tears down the parser worker; calling
  // cleanup() alone would leave that worker alive for the tab's lifetime.
  void cached.task.destroy();
  documentCache.delete(id);
}

export function closeAllDocuments(): void {
  for (const id of [...documentCache.keys()]) closeDocument(id);
}
