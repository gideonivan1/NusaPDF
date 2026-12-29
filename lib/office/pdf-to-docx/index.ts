/**
 * PDF to Word, end to end: read each page's primitives, reconstruct layout,
 * rasterise the figures, and assemble the .docx.
 *
 * Environment-neutral. The caller supplies the pdf.js document, the `docx`
 * module, and a canvas backend — the browser passes `<canvas>`, the
 * verification script passes @napi-rs/canvas — so the conversion users get is
 * byte-for-byte the conversion the tests check.
 */

import type * as Docx from 'docx';
import type { PDFDocumentProxy, PDFPageProxy } from 'pdfjs-dist';
import { readPageContent, uprightRotation, type OpsTable, type PageContent } from '@/lib/pdf/page-content';
import { buildScanContent } from '@/lib/ocr/scan-content';
import type { ScanPage } from '@/lib/ocr/scan-page';
import { straighten } from '@/lib/ocr/read-page';
import { analyzeSections } from './layout';
import { attachLinks } from './links';
import type { Block, DocumentModel, FigureBlock } from './model';
import { buildDocx, type RasterImage } from './write-docx';

export type { DocumentModel } from './model';

/** The slice of a 2D canvas this module needs, satisfied by DOM and Node canvases. */
export interface CanvasLike {
  width: number;
  height: number;
  getContext(type: '2d'): unknown;
}

export interface CanvasBackend {
  create(width: number, height: number): CanvasLike;
  encode(canvas: CanvasLike, format: 'jpeg' | 'png', quality: number): Promise<Uint8Array>;
}

export interface PdfToDocxOptions {
  pdfjsOps: OpsTable;
  docx: typeof Docx;
  canvas: CanvasBackend;
  /** Pages that are pictures of text, already read by OCR. */
  scans?: ScanPage[];
  /** Highlight the words OCR was unsure of. */
  markUncertain?: boolean;
  onProgress?: (done: number, total: number, label?: string) => void;
  signal?: AbortSignal;
}

/** Longest edge of a page render. Keeps a 3× A4 render (~1800 × 2500) within reach of phones. */
const MAX_RENDER_EDGE = 3000;

export async function convertPdfToDocx(
  pdf: PDFDocumentProxy,
  pageNumbers: number[],
  options: PdfToDocxOptions,
): Promise<{ document: Docx.Document; sections: DocumentModel[] }> {
  const total = pageNumbers.length * 2 + 1;
  let step = 0;
  const tick = (label: string) => options.onProgress?.(++step, total, label);

  const scans = new Map((options.scans ?? []).map((scan) => [scan.pageNumber, scan]));
  const read = new Map(
    buildScanContent([...scans.values()], { markUncertain: options.markUncertain ?? false }).map((content) => [
      content.pageNumber,
      content,
    ]),
  );

  const contents: PageContent[] = [];
  for (const pageNumber of pageNumbers) {
    options.signal?.throwIfAborted();
    const page = await pdf.getPage(pageNumber);
    contents.push(read.get(pageNumber) ?? (await readPageContent(page, options.pdfjsOps, await uprightRotation(page))));
    tick(`Membaca tata letak halaman ${pageNumber}…`);
    await yieldToEventLoop();
  }

  await attachLinks(pdf, contents);
  const sections = analyzeSections(contents);
  const rotations = new Map(contents.map((content) => [content.pageNumber, content.rotation]));

  const images = new Map<FigureBlock, RasterImage>();
  for (const pageModel of sections.flatMap(({ pages }) => pages)) {
    options.signal?.throwIfAborted();
    const figures = collectFigures(pageModel.blocks);
    if (figures.length > 0) {
      const page = await pdf.getPage(pageModel.pageNumber);
      const rendered = await rasterise(
        page,
        figures,
        options.canvas,
        rotations.get(pageModel.pageNumber),
        scans.get(pageModel.pageNumber),
      );
      rendered.forEach((image, index) => images.set(figures[index], image));
    }
    tick(`Menyalin gambar halaman ${pageModel.pageNumber}…`);
    await yieldToEventLoop();
  }

  const document = buildDocx(sections, images, options.docx);
  tick('Menyusun dokumen Word…');
  return { document, sections };
}

function collectFigures(blocks: Block[]): FigureBlock[] {
  const out: FigureBlock[] = [];
  for (const block of blocks) {
    if (block.kind === 'figure') out.push(block);
    else if (block.kind === 'paragraph') out.push(...block.runs.flatMap(({ picture }) => (picture ? [picture.figure] : [])));
    else if (block.kind === 'table') {
      for (const row of block.rows) for (const cell of row.cells) out.push(...collectFigures(cell.blocks));
    }
  }
  return out;
}

/** Turns the paper around a stamp or signature white, so it does not show as a grey box. */
function whiten(context: CanvasRenderingContext2D, width: number, height: number): void {
  const image = context.getImageData(0, 0, width, height);
  const { data } = image;
  for (let channel = 0; channel < 3; channel++) {
    const counts = new Uint32Array(256);
    for (let i = channel; i < data.length; i += 4) counts[data[i]]++;
    // Paper is the commonest bright shade; the white of erased words is not it.
    let paper = 254;
    for (let value = 160; value < 254; value++) if (counts[value] > counts[paper] || paper === 254) paper = value;
    const gain = 255 / (paper * 0.94);
    for (let i = channel; i < data.length; i += 4) data[i] = Math.min(255, data[i] * gain);
  }
  context.putImageData(image, 0, 0);
}

/**
 * Renders the page once at the sharpest scale any of its figures needs, then
 * cuts each figure out of that render.
 *
 * Cropping a render rather than extracting the embedded image streams is
 * deliberate: it reproduces exactly what the reader saw — masks, colour
 * spaces, clipping, overlapping pictures, and drawn shapes with their labels
 * all come out right, where raw streams would need each of those rebuilt.
 */
async function rasterise(
  page: PDFPageProxy,
  figures: FigureBlock[],
  backend: CanvasBackend,
  /** The page's own when left out. */
  rotation?: number,
  scan?: ScanPage,
): Promise<RasterImage[]> {
  const base = page.getViewport({ scale: 1, rotation });
  const wanted = Math.max(...figures.map((figure) => figure.scale));
  const scale = Math.min(wanted, MAX_RENDER_EDGE / Math.max(base.width, base.height));
  const viewport = page.getViewport({ scale, rotation });

  let canvas = backend.create(Math.ceil(viewport.width), Math.ceil(viewport.height));
  const context = canvas.getContext('2d') as CanvasRenderingContext2D;
  context.fillStyle = '#ffffff';
  context.fillRect(0, 0, canvas.width, canvas.height);

  await page.render({
    canvas: canvas as unknown as HTMLCanvasElement,
    canvasContext: context,
    viewport,
  }).promise;

  if (scan && figures.some((figure) => figure.floating)) {
    // Words now typed on top of a stamp or signature must not show beneath it too.
    const cleaned = backend.create(canvas.width, canvas.height);
    const cleanedContext = cleaned.getContext('2d') as CanvasRenderingContext2D;
    cleanedContext.fillStyle = '#ffffff';
    cleanedContext.fillRect(0, 0, cleaned.width, cleaned.height);
    straighten(cleanedContext, canvas as unknown as HTMLCanvasElement, scan.skew);
    for (const { x0, y0, x1, y1 } of scan.lines.flatMap(({ words }) => words)) {
      cleanedContext.fillRect(x0 * scale - 1, y0 * scale - 1, (x1 - x0) * scale + 2, (y1 - y0) * scale + 2);
    }
    canvas.width = 0;
    canvas.height = 0;
    canvas = cleaned;
  }

  const out: RasterImage[] = [];
  for (const figure of figures) {
    const rect = figure.source ?? figure.rect;
    const sx = Math.max(0, Math.floor(rect.x0 * scale));
    const sy = Math.max(0, Math.floor(rect.y0 * scale));
    const sw = Math.max(1, Math.min(canvas.width - sx, Math.ceil((rect.x1 - rect.x0) * scale)));
    const sh = Math.max(1, Math.min(canvas.height - sy, Math.ceil((rect.y1 - rect.y0) * scale)));

    const crop = backend.create(sw, sh);
    const cropContext = crop.getContext('2d') as CanvasRenderingContext2D;
    cropContext.drawImage(canvas as unknown as CanvasImageSource, sx, sy, sw, sh, 0, 0, sw, sh);

    if (figure.floating && !figure.inFront) whiten(cropContext, sw, sh);

    const data = await backend.encode(crop, figure.format, 0.9);
    out.push({ data, type: figure.format === 'png' ? 'png' : 'jpg' });

    crop.width = 0;
    crop.height = 0;
  }

  canvas.width = 0;
  canvas.height = 0;
  return out;
}

function yieldToEventLoop(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}
