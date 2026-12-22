/**
 * Measures a scanned page for PDF to Word: where every word sits, how heavy its
 * strokes are, the lines of its tables, and whatever could not be read as text.
 */
import type { PDFPageProxy } from 'pdfjs-dist';
import { readPageContent, type OpsTable, type Rect, type TextRun } from '../pdf/page-content';
import type { GrayImage, Rule } from './grid';
import type { MergedWord } from './merge';
import { baselineOf, coveredBy, readSheet, type Box, type ReadOptions } from './read-page';

/** In points on the straightened page, y growing downward. */
export interface ScanWord extends Rect {
  text: string;
  uncertain: boolean;
  baseline: number;
  /** Typical width of the strokes, which is what tells bold from regular. */
  stem: number;
}

export interface ScanTable extends Rect {
  rowCount: number;
  /** Column boundaries, left to right. */
  columns: number[];
  cells: {
    row: number;
    column: number;
    rowSpan: number;
    columnSpan: number;
    /** On the borders. */
    rect: Rect;
    lines: ScanWord[][];
  }[];
}

export interface ScanPage {
  pageNumber: number;
  width: number;
  height: number;
  lines: { words: ScanWord[]; inTable: boolean }[];
  /** The ruled tables, top to bottom. Their lines are among `lines` too. */
  tables: ScanTable[];
  /** Table borders and loose rules, as thin rectangles. */
  rules: Rect[];
  /** Ink that is not text: logos, stamps, signatures, and anything unread. */
  pictures: Rect[];
  /** Digital text on top of the scan. */
  digital: TextRun[];
  skew: number;
  /** Mostly picture; better carried over whole than taken apart. */
  mostlyPicture: boolean;
}

/** Side of the squares ink is counted in: about a millimetre at 300 dpi. */
const TILE = 12;
/** Squares this far apart are one picture. */
const REACH = 2;
const DARK = 180;
const MAX_UNREAD = 30;

export async function measureScan(page: PDFPageProxy, ops: OpsTable, options: ReadOptions): Promise<ScanPage> {
  const { gray, tables, rules, around, cells, viewport, skew } = await readSheet(page, options);
  const { runs: digital } = await readPageContent(page, ops);
  const { scale } = viewport;

  const existing = digital
    .filter((run) => run.text.trim())
    .map((run): Box => [run.x0 * scale, run.top * scale, run.x1 * scale, run.bottom * scale]);
  const fresh = (line: MergedWord[]) => line.filter(({ box }) => !existing.some((other) => coveredBy(box, other)));

  // Letters read out of a logo or a signature come out as low-confidence noise.
  // Their ink stays, and if a picture forms around it they are dropped.
  const isDoubtful = (word: MergedWord) => word.uncertain && word.confidence < 55;
  const outside = around.map((line) => ({ words: fresh(line), inTable: false }));
  const within = cells.map((table) =>
    table.map((cell) => cell.map((line) => ({ words: fresh(line), inTable: true }))),
  );
  const lines = [...outside, ...within.flat(2)];
  const readable = lines.flatMap(({ words }) => words.filter((word) => !isDoubtful(word)).map(({ box }) => box));

  const borders = tables.flatMap((table) => table.cells.flatMap(({ box: [x0, y0, x1, y1] }): Box[] => [
    [x0, y0, x1, y0],
    [x0, y1, x1, y1],
    [x0, y0, x0, y1],
    [x1, y0, x1, y1],
  ]));
  // The serifs of bold capitals join up into something that looks like a rule.
  const alongText = ([x0, y, x1]: Box) =>
    lines.some(({ words }) =>
      words.some((word) => {
        const [left, top, right] = word.box;
        return left < x1 && right > x0 && y > top - 4 && y < baselineOf(word) + 3;
      }),
    );
  const straight = rules
    .map(({ position, from, to }: Rule): Box => [from, position, to, position])
    .filter((box) => !alongText(box));

  // The flat top of a round stamp looks like a short rule. Its ink stays, and
  // the stamp that forms around it shows what it is.
  const isLong = ([x0, , x1]: Box) => x1 - x0 > gray.width * 0.3;
  const found = findPictures(gray, [
    ...[...readable, ...existing].map((box) => grow(box, 4)),
    ...[...borders, ...straight.filter(isLong)].map((box) => grow(box, 10)),
  ]);
  const pictures = [...found.pictures];
  for (let i = 0; i < pictures.length; i++) {
    for (let j = pictures.length - 1; j > i; j--) {
      if (!touches(pictures[i], pictures[j])) continue;
      pictures[i] = enclose(pictures[i], pictures[j]);
      pictures.splice(j, 1);
      j = pictures.length;
    }
  }
  const loose = straight.filter((rule) => isLong(rule) || !pictures.some((picture) => touches(picture, rule)));
  const inPicture = ({ box }: MergedWord) =>
    pictures.some(
      ([x0, y0, x1, y1]) =>
        (box[0] + box[2]) / 2 > x0 && (box[0] + box[2]) / 2 < x1 && (box[1] + box[3]) / 2 > y0 && (box[1] + box[3]) / 2 < y1,
    );

  // Print that was not read at all must not vanish without a trace, so it comes
  // along as a small picture. A page with dozens of these is just dirty.
  const words = lines.flatMap((line) => line.words);
  const unread = found.scraps.filter(
    (scrap) => ![...pictures, ...words.map(({ box }) => box), ...existing, ...loose].some((box) => touches(box, scrap)),
  );
  if (unread.length <= MAX_UNREAD) pictures.push(...unread);

  // Half a line under a stamp is worse than none: the rest of it stays picture too.
  const withoutNoise = (words: MergedWord[]) => {
    const kept = words.filter((word) => !(isDoubtful(word) && inPicture(word)));
    return kept.length === words.length ? words : kept.filter((word) => !inPicture(word));
  };

  const toPoints = ([x0, y0, x1, y1]: Box): Rect => ({ x0: x0 / scale, y0: y0 / scale, x1: x1 / scale, y1: y1 / scale });
  const pageArea = gray.width * gray.height;
  const measured = new Map(
    lines.map((line) => [
      line,
      {
        inTable: line.inTable,
        words: withoutNoise(line.words).map((word) => ({
          ...toPoints(word.box),
          text: word.text,
          uncertain: word.uncertain,
          baseline: baselineOf(word) / scale,
          stem: stemWidth(gray, word.box) / scale,
        })),
      },
    ]),
  );

  return {
    pageNumber: page.pageNumber,
    width: gray.width / scale,
    height: gray.height / scale,
    lines: [...measured.values()].filter(({ words }) => words.length > 0),
    tables: tables.map(({ rows, columns, cells: boxes }, t) => ({
      ...toPoints([columns[0], rows[0], columns.at(-1)!, rows.at(-1)!]),
      rowCount: rows.length - 1,
      columns: columns.map((x) => x / scale),
      cells: boxes.map(({ row, column, box }, c) => ({
        row,
        column,
        rowSpan: rows.indexOf(box[3]) - row,
        columnSpan: columns.indexOf(box[2]) - column,
        rect: toPoints(box),
        lines: within[t][c].map((line) => measured.get(line)!.words).filter((words) => words.length > 0),
      })),
    })),
    rules: unique([...borders, ...loose]).map((box) => {
      const { x0, y0, x1, y1 } = toPoints(box);
      const thickness = loose.includes(box) ? Math.min(3, Math.max(0.5, ruleThickness(gray, box) / scale)) : 0.5;
      return y0 === y1
        ? { x0, x1, y0: y0 - thickness / 2, y1: y0 + thickness / 2 }
        : { y0, y1, x0: x0 - thickness / 2, x1: x0 + thickness / 2 };
    }),
    pictures: pictures.map(toPoints),
    digital,
    skew,
    mostlyPicture: pictures.some(([x0, y0, x1, y1]) => (x1 - x0) * (y1 - y0) > pageArea * 0.45),
  };
}

const grow = ([x0, y0, x1, y1]: Box, by: number): Box => [x0 - by, y0 - by, x1 + by, y1 + by];

const enclose = (a: Box, b: Box): Box => [
  Math.min(a[0], b[0]),
  Math.min(a[1], b[1]),
  Math.max(a[2], b[2]),
  Math.max(a[3], b[3]),
];

const touches = (a: Box, b: Box) => a[0] <= b[2] && b[0] <= a[2] && a[1] <= b[3] && b[1] <= a[3];

/** Neighbouring cells share a border; one copy is enough. */
function unique(boxes: Box[]): Box[] {
  return [...new Map(boxes.map((box) => [box.map(Math.round).join(), box])).values()];
}

/** Typical length of the dark stretches across the middle of a word, in pixels. */
function stemWidth({ data, width }: GrayImage, [x0, y0, x1, y1]: Box): number {
  const lengths: number[] = [];
  const tall = y1 - y0;
  for (let y = Math.round(y0 + tall * 0.25); y < y1 - tall * 0.25; y++) {
    let run = 0;
    for (let x = Math.round(x0); x <= x1; x++) {
      if (x < x1 && data[y * width + x] < 140) run++;
      else if (run > 0) {
        lengths.push(run);
        run = 0;
      }
    }
  }
  lengths.sort((a, b) => a - b);
  // The strokes of small print are two or three pixels wide, so whole pixels are
  // too coarse; the average of the ordinary ones is not.
  const middle = lengths[lengths.length >> 1] ?? 0;
  const strokes = lengths.filter((length) => length <= middle * 2);
  return strokes.reduce((sum, length) => sum + length, 0) / Math.max(1, strokes.length);
}

/** How many pixels thick a horizontal rule is. */
function ruleThickness({ data, width, height }: GrayImage, [x0, at, x1]: Box): number {
  const measured: number[] = [];
  for (let k = 1; k < 20; k++) {
    const x = Math.round(x0 + ((x1 - x0) * k) / 20);
    let count = 0;
    for (let y = Math.max(0, Math.round(at) - 12); y < Math.min(height, at + 13); y++) {
      if (data[y * width + x] < 140) count++;
    }
    measured.push(count);
  }
  measured.sort((a, b) => a - b);
  return measured[measured.length >> 1];
}

/** Boxes around the ink left once everything in `known` is taken away. */
function findPictures({ data, width, height }: GrayImage, known: Box[]): { pictures: Box[]; scraps: Box[] } {
  const ink = data.slice();
  for (const [x0, y0, x1, y1] of known) {
    const [from, to] = [Math.max(0, Math.floor(x0)), Math.min(width, Math.ceil(x1))];
    for (let y = Math.max(0, Math.floor(y0)); y < Math.min(height, y1); y++) {
      if (to > from) ink.fill(255, y * width + from, y * width + to);
    }
  }

  const across = Math.floor(width / TILE);
  const down = Math.floor(height / TILE);
  const inked = new Uint8Array(across * down);
  for (let r = 0; r < down; r++) {
    for (let c = 0; c < across; c++) {
      let dark = 0;
      for (let y = r * TILE; y < (r + 1) * TILE; y++) {
        for (let x = c * TILE; x < (c + 1) * TILE; x++) if (ink[y * width + x] < DARK) dark++;
      }
      if (dark >= TILE * TILE * 0.06) inked[r * across + c] = 1;
    }
  }

  const pictures: Box[] = [];
  const scraps: Box[] = [];
  for (let start = 0; start < inked.length; start++) {
    if (inked[start] !== 1) continue;
    let [left, top, right, bottom, count] = [across, down, 0, 0, 0];
    const stack = [start];
    inked[start] = 2;
    while (stack.length > 0) {
      const at = stack.pop()!;
      const [r, c] = [Math.floor(at / across), at % across];
      count++;
      [left, right, top, bottom] = [Math.min(left, c), Math.max(right, c), Math.min(top, r), Math.max(bottom, r)];
      for (let y = Math.max(0, r - REACH); y <= Math.min(down - 1, r + REACH); y++) {
        for (let x = Math.max(0, c - REACH); x <= Math.min(across - 1, c + REACH); x++) {
          if (inked[y * across + x] !== 1) continue;
          inked[y * across + x] = 2;
          stack.push(y * across + x);
        }
      }
    }

    const [w, h] = [right - left + 1, bottom - top + 1];
    // The shadows scanners leave along the edge of the glass.
    const atEdge = left <= 2 || top <= 2 || right >= across - 3 || bottom >= down - 3;
    const shadow = atEdge && (Math.min(w, h) <= 8 || count < w * h * 0.1);
    if (shadow) continue;
    const box: Box = [left * TILE - 6, top * TILE - 6, (right + 1) * TILE + 6, (bottom + 1) * TILE + 6];
    // Anything no taller than a line of print is a word that was not read.
    const large = Math.min(w, h) >= 5 && Math.max(w, h) >= 7;
    if (large) pictures.push(box);
    else if (count >= 4 && w >= 3) scraps.push(box);
  }
  // The loose end of a signature still belongs to it.
  const loose = scraps.filter((scrap) => {
    const at = pictures.findIndex((picture) => touches(grow(picture, 30), scrap));
    if (at >= 0) pictures[at] = enclose(pictures[at], scrap);
    return at < 0;
  });
  return { pictures, scraps: loose };
}
