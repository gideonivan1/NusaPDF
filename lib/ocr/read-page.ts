/**
 * Reads one scanned PDF page into words placed in PDF coordinates.
 *
 * Isomorphic on purpose: it needs a pdf.js page, a way to make a canvas, and an
 * engine, so the site, the command line, and the tests all run this same code.
 */
import type { PDFPageProxy, PageViewport } from 'pdfjs-dist';
import { readPageContent, type OpsTable } from '../pdf/page-content';
import type { OcrEngine } from './engine';
import { detectSkew, detectTables, toGray } from './grid';
import type { MergedWord } from './merge';

/** A word as the text layer needs it: PDF points, in the page's own axes. */
export interface PlacedWord {
  text: string;
  uncertain: boolean;
  /** Start of the baseline. */
  x: number;
  y: number;
  /** From the start to the end of the baseline, so it carries the direction too. */
  dx: number;
  dy: number;
  size: number;
}

/** A stretch of running text, or a table as rows of cells of lines. */
export type Block =
  | { kind: 'text'; lines: PlacedWord[][] }
  | { kind: 'table'; rows: PlacedWord[][][][] };

export interface PageReading {
  /** Top to bottom. */
  blocks: Block[];
  /** Every line of every block, table cells row by row. */
  lines: PlacedWord[][];
  skew: number;
}

export interface ReadOptions {
  engine: OcrEngine;
  createCanvas: (width: number, height: number) => HTMLCanvasElement;
  /** Turn applied on top of the page's own rotation so the text stands upright. */
  rotation?: number;
  onProgress?: (done: number, total: number) => void;
}

/** What Tesseract is trained for. */
const DPI = 300;
/** Mobile Safari refuses canvases above 16.7 million pixels. */
const MAX_PIXELS = 16_000_000;
/** Keeps the rules themselves out of a cell. */
const INSET = 6;
/** Tesseract misses letters that touch the edge of the image. */
const PADDING = 20;
/** Fewer characters than this is a stray stamp or page number, not a text layer. */
const MIN_TEXT = 20;

/**
 * True for a page whose content is a picture. Text drawn on top of the scan does
 * not count against it: electronic signatures add a printed footer to a page
 * that is otherwise a photograph of paper. A layer of invisible text does, since
 * that is what an earlier OCR leaves behind.
 */
export async function isScanned(page: PDFPageProxy, ops: OpsTable): Promise<boolean> {
  const length = (text: string) => text.replace(/\s/g, '').length;
  const { items } = await page.getTextContent();
  const all = items.reduce((sum, item) => sum + ('str' in item ? length(item.str) : 0), 0);
  if (all <= MIN_TEXT) return true;

  const { runs, images, width, height } = await readPageContent(page, ops);
  const visible = runs.reduce((sum, run) => sum + length(run.text), 0);
  const covered = images.reduce(
    (sum, { rect }) => sum + (rect.x1 - rect.x0) * (rect.y1 - rect.y0),
    0,
  );
  return covered >= width * height * 0.5 && all - visible <= MIN_TEXT;
}

export async function readScannedPage(page: PDFPageProxy, options: ReadOptions): Promise<PageReading> {
  const { engine, onProgress } = options;
  const rotation = (page.rotate + (options.rotation ?? 0)) % 360;
  const paper = page.getViewport({ scale: 1, rotation });
  const scale = Math.min(DPI / 72, Math.sqrt(MAX_PIXELS / (paper.width * paper.height)));
  const viewport = page.getViewport({ scale, rotation });

  const blank = (width: number, height: number) => {
    const canvas = options.createCanvas(Math.ceil(width), Math.ceil(height));
    const context = canvas.getContext('2d', { willReadFrequently: true });
    if (!context) throw new Error('Canvas 2D tidak tersedia');
    context.fillStyle = '#ffffff';
    context.fillRect(0, 0, canvas.width, canvas.height);
    return { canvas, context };
  };
  type Sheet = ReturnType<typeof blank>;
  const grayOf = ({ canvas, context }: Sheet) =>
    toGray(context.getImageData(0, 0, canvas.width, canvas.height).data, canvas.width, canvas.height);
  /** Frees the pixels now instead of whenever garbage collection gets to it. */
  const release = ({ canvas }: Sheet) => {
    canvas.width = 0;
    canvas.height = 0;
  };

  let sheet = blank(viewport.width, viewport.height);
  await page.render({ canvas: sheet.canvas, canvasContext: sheet.context, viewport }).promise;

  const { width, height } = sheet.canvas;
  const skew = detectSkew(grayOf(sheet));
  if (skew !== 0) {
    const straight = blank(width, height);
    straight.context.translate(width / 2, height / 2);
    straight.context.rotate((-skew * Math.PI) / 180);
    straight.context.drawImage(sheet.canvas, -width / 2, -height / 2);
    straight.context.resetTransform();
    release(sheet);
    sheet = straight;
  }

  const existing = await existingText(page, viewport);
  const place = placer(viewport, skew, width, height);
  const finish = (lines: MergedWord[][], offsetX = 0, offsetY = 0) =>
    lines
      .map((line) =>
        line
          .map((word) => place(word, offsetX, offsetY))
          .filter(({ box }) => !existing.some((other) => coveredBy(box, other)))
          .map(({ word }) => word),
      )
      .filter((line) => line.length > 0);

  const tables = detectTables(grayOf(sheet));
  const total = tables.reduce((sum, { cells }) => sum + cells.length, 1);
  let done = 0;
  const tick = () => onProgress?.(++done, total);

  const readCell = async ([x0, y0, x1, y1]: Box) => {
    const [left, top] = [x0 + INSET, y0 + INSET];
    const [w, h] = [x1 - INSET - left, y1 - INSET - top];
    if (w < 8 || h < 8) return [];
    const cell = blank(w + PADDING * 2, h + PADDING * 2);
    cell.context.drawImage(sheet.canvas, left, top, w, h, PADDING, PADDING, w, h);
    const lines = await engine.read(cell.canvas, 'block');
    release(cell);
    return finish(lines, left - PADDING, top - PADDING);
  };

  const readTables = await Promise.all(
    tables.map(async ({ rows, columns, cells }) => {
      const grid: PlacedWord[][][][] = rows.slice(1).map(() => columns.slice(1).map(() => []));
      await Promise.all(
        cells.map(async ({ box, row, column }) => {
          grid[row][column] = await readCell(box);
          tick();
        }),
      );
      return grid;
    }),
  );

  // Whatever surrounds the tables is read as ordinary text.
  for (const { rows, columns } of tables) {
    const [x, y] = [columns[0] - INSET * 2, rows[0] - INSET * 2];
    sheet.context.fillStyle = '#ffffff';
    sheet.context.fillRect(x, y, columns.at(-1)! + INSET * 2 - x, rows.at(-1)! + INSET * 2 - y);
  }
  const around = await engine.read(sheet.canvas, 'page');
  release(sheet);
  tick();

  // Text above a table goes before it, so a copied page reads in order.
  const blocks: Block[] = [];
  const tops = tables.map(({ rows }) => rows[0]);
  for (let i = 0; i <= tables.length; i++) {
    const [from, to] = [tops[i - 1] ?? -Infinity, tops[i] ?? Infinity];
    const lines = finish(around.filter(([word]) => word && word.box[1] >= from && word.box[1] < to));
    if (lines.length > 0) blocks.push({ kind: 'text', lines });
    if (i < tables.length) blocks.push({ kind: 'table', rows: readTables[i] });
  }

  return {
    blocks,
    lines: blocks.flatMap((block) => (block.kind === 'text' ? block.lines : block.rows.flat(2))),
    skew,
  };
}

type Box = [number, number, number, number];

/** Turns pixels on the straightened page into PDF points on the page as it is. */
function placer(viewport: PageViewport, skew: number, width: number, height: number) {
  const cos = Math.cos((skew * Math.PI) / 180);
  const sin = Math.sin((skew * Math.PI) / 180);
  const unturn = (x: number, y: number): [number, number] => {
    const [fromX, fromY] = [x - width / 2, y - height / 2];
    return [fromX * cos - fromY * sin + width / 2, fromX * sin + fromY * cos + height / 2];
  };

  return (word: MergedWord, offsetX: number, offsetY: number): { word: PlacedWord; box: Box } => {
    const [x0, y0, x1, y1] = word.box;
    // Tesseract's line metrics are occasionally wild on short lines; the word's
    // own box is then the better guide.
    const tall = y1 - y0;
    const baseline = word.baseline > y0 && word.baseline <= y1 + tall ? word.baseline : y1;
    const size = word.size >= tall * 0.8 && word.size <= tall * 3 ? word.size : tall;

    const start = unturn(x0 + offsetX, baseline + offsetY);
    const end = unturn(x1 + offsetX, baseline + offsetY);
    const [x, y] = viewport.convertToPdfPoint(...start) as [number, number];
    const [endX, endY] = viewport.convertToPdfPoint(...end) as [number, number];

    const [left, middle] = unturn(x0 + offsetX, (y0 + y1) / 2 + offsetY);
    const [right] = unturn(x1 + offsetX, (y0 + y1) / 2 + offsetY);
    return {
      word: {
        text: word.text,
        uncertain: word.uncertain,
        x,
        y,
        dx: endX - x,
        dy: endY - y,
        size: size / viewport.scale,
      },
      box: [left, middle - tall / 2, right, middle + tall / 2],
    };
  };
}

/** Boxes of the text the page already has, in pixels, so it is not added twice. */
async function existingText(page: PDFPageProxy, viewport: PageViewport): Promise<Box[]> {
  const { items } = await page.getTextContent();
  return items.flatMap((item): Box[] => {
    if (!('str' in item) || !item.str.trim()) return [];
    const [a, b, c, d, x, y] = item.transform as number[];
    const along = Math.hypot(a, b) || 1;
    const up = Math.hypot(c, d) || 1;
    const corner = (w: number, h: number) =>
      viewport.convertToViewportPoint(x + (a / along) * w + (c / up) * h, y + (b / along) * w + (d / up) * h);
    const corners = [corner(0, 0), corner(item.width, 0), corner(0, item.height), corner(item.width, item.height)];
    const xs = corners.map((point) => point[0] as number);
    const ys = corners.map((point) => point[1] as number);
    return [[Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]];
  });
}

function coveredBy(word: Box, other: Box): boolean {
  const width = Math.min(word[2], other[2]) - Math.max(word[0], other[0]);
  const height = Math.min(word[3], other[3]) - Math.max(word[1], other[1]);
  return width > 0 && height > 0 && width * height > (word[2] - word[0]) * (word[3] - word[1]) * 0.5;
}
