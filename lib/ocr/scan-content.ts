/**
 * Turns measured scans into the page primitives PDF to Word works from, so that
 * one layout engine rebuilds paragraphs, columns, and tables for both kinds of
 * PDF.
 *
 * That engine expects the exact figures a digital PDF has. A scan only has
 * measurements, each a little off, so what must be equal is made equal here:
 * one font for the document, a few sizes, shared edges, and pages that line up
 * although each lay on the scanner differently.
 */
import type { PageContent, Rect, TextRun } from '../pdf/page-content';
import { DOCUMENT_FONTS, type FaceWidths } from './font-widths';
import type { ScanPage, ScanWord } from './scan-page';

type Line = ScanPage['lines'][number];

/** Edges measured this close to each other are the same edge, in points. */
const SAME_EDGE = 3;
/** Strokes this much heavier than the document's usual ones are bold. */
const BOLD = 1.28;
/** In small print a stroke is two pixels wide, and a smudge adds a third of that. */
const BOLD_SMALL = 1.5;
const SMALL = 8;

export function buildScanContent(pages: ScanPage[], { markUncertain }: { markUncertain: boolean }): PageContent[] {
  const lines = pages.flatMap((page) => page.lines);
  const bold = findBold(lines);
  const family = findFamily(lines, bold);
  const sizes = findSizes(pages, bold, family);
  const aligned = alignPages(pages);

  return aligned.map(({ page, lines: placed, move }, index) => {
    if (page.mostlyPicture || (placed.length === 0 && page.pictures.length > 0)) return wholePage(page);
    const source = pages[index].lines;

    const runs = placed.flatMap((words, i) =>
      words.map((word, k): TextRun => {
        const original = source[i].words[k];
        const size = sizes.get(source[i])!;
        // Tight print leaves gaps too small for the layout engine to call a space.
        const next = words[k + 1];
        const tight = next !== undefined && next.x0 - word.x1 <= size * 0.16;
        return {
          text: tight ? `${word.text} ` : word.text,
          x0: word.x0,
          x1: word.x1,
          baseline: word.baseline,
          top: word.baseline - size * 0.8,
          bottom: word.baseline + size * 0.2,
          size,
          font: { family: family.family, bold: bold.has(original), italic: false },
          color: '#000000',
          uncertain: (markUncertain && word.uncertain) || undefined,
        };
      }),
    );

    return {
      pageNumber: page.pageNumber,
      width: page.width,
      height: page.height,
      runs: [...runs, ...page.digital],
      shapes: page.rules.map((rect) => ({
        rect: { ...rect, x0: move(rect.x0), x1: move(rect.x1) },
        paint: 'fill' as const,
        color: '#000000',
        lineWidth: 0,
        axisAligned: true,
      })),
      images: [],
      pictures: page.pictures.map((rect) => ({ rect: { ...rect, x0: move(rect.x0), x1: move(rect.x1) }, source: rect })),
    };
  });
}

function wholePage({ pageNumber, width, height }: ScanPage): PageContent {
  const rect = { x0: 0, y0: 0, x1: width, y1: height };
  return { pageNumber, width, height, runs: [], shapes: [], images: [{ rect, nativeWidth: width * 3, nativeHeight: height * 3 }] };
}

const letters = (text: string) => text.replace(/[^\p{L}\p{N}]/gu, '').length;
const total = (values: number[]) => values.reduce((sum, value) => sum + value, 0);

/** The value below which `share` of the total weight lies. */
function weightedQuantile(items: { value: number; weight: number }[], share: number): number {
  const sorted = [...items].sort((a, b) => a.value - b.value);
  let left = total(sorted.map(({ weight }) => weight)) * share;
  for (const { value, weight } of sorted) {
    left -= weight;
    if (left <= 0) return value;
  }
  return 0;
}

/* ------------------------------------------------------------------ fonts */

/** Width of a word's ink per point of font size. */
function inkWidth(text: string, { widths, edge }: FaceWidths): number {
  let sum = -edge;
  for (const c of text) sum += widths[c.charCodeAt(0) - 32] ?? 0;
  return sum / 1000;
}

/** Words read well enough, and long enough, to measure a font by. */
function measurable(words: ScanWord[]): ScanWord[] {
  return words.filter(({ text, uncertain }) => !uncertain && text.length >= 3 && /^[ -~]+$/.test(text));
}

function findBold(lines: Line[]): Set<ScanWord> {
  // Stroke against letter height: a heading is larger without being bolder.
  const [arial] = DOCUMENT_FONTS;
  const weightOf = new Map<ScanWord, number>();
  const small = new Set<ScanWord>();
  for (const { words } of lines) {
    const good = measurable(words);
    const size =
      total(good.map((word) => word.x1 - word.x0)) / total(good.map(({ text }) => inkWidth(text, arial.regular)));
    for (const word of words) {
      if (size < SMALL) small.add(word);
      if (size > 0 && word.stem > 0 && letters(word.text) >= 2) weightOf.set(word, word.stem / size);
    }
  }
  const usual = weightedQuantile(
    [...weightOf].map(([word, value]) => ({ value, weight: letters(word.text) })),
    0.3,
  );

  const bold = new Set<ScanWord>();
  for (const words of rowsOf(lines)) {
    const heavy = words.map((word) => {
      const weight = (weightOf.get(word) ?? 0) / usual;
      // Too close to call on its own; the words beside it decide.
      return weight > (small.has(word) ? BOLD_SMALL : BOLD) ? true : weight > 0 && weight < 1.12 ? false : null;
    });
    words.forEach((word, i) => {
      const before = heavy.slice(0, i).findLast((value) => value !== null) ?? null;
      const after = heavy.slice(i + 1).find((value) => value !== null) ?? null;
      // A word whose neighbours on both sides agree is the one mismeasured, and
      // punctuation goes along with what it follows.
      const agreed = before !== null && before === after ? before : (heavy[i] ?? before ?? after);
      // Nobody can tell one bold word from one smudged word.
      const alone = agreed && before === false && after === false;
      if (agreed && !alone) bold.add(word);
    });
  }
  return bold;
}

/** Lines, with the cells of one table row strung together: headings are bold as a row. */
function rowsOf(lines: Line[]): ScanWord[][] {
  const rows: { words: ScanWord[]; inTable: boolean }[] = [];
  for (const { words, inTable } of lines) {
    const last = rows.at(-1);
    const beside =
      inTable && last?.inTable && Math.abs(last.words[0].baseline - words[0].baseline) < 3 && words[0].x0 > last.words.at(-1)!.x1;
    if (beside) last.words.push(...words);
    else rows.push({ words: [...words], inTable });
  }
  return rows.map(({ words }) => words);
}

type Family = (typeof DOCUMENT_FONTS)[number];

/** What size the words of a line suggest, and how badly they disagree. */
function fit(words: ScanWord[], bold: Set<ScanWord>, family: Family): { size: number; error: number } {
  const natural = words.map((word) => inkWidth(word.text, bold.has(word) ? family.bold : family.regular));
  const measured = words.map((word) => word.x1 - word.x0);
  const size = total(measured) / total(natural);
  return { size, error: total(measured.map((width, i) => Math.abs(width - natural[i] * size))) };
}

/** The font whose letter widths explain the words best. */
function findFamily(lines: Line[], bold: Set<ScanWord>): Family {
  const samples = lines.map(({ words }) => measurable(words)).filter((words) => words.length >= 3);
  let best = DOCUMENT_FONTS[0];
  let least = Infinity;
  for (const family of DOCUMENT_FONTS) {
    const error = total(samples.map((words) => fit(words, bold, family).error));
    if (error < least * 0.97) [best, least] = [family, error];
  }
  return best;
}

/**
 * One size per line, out of the few a document really uses. Short lines measure
 * poorly, so they take the nearest size found on long ones.
 */
function findSizes(pages: ScanPage[], bold: Set<ScanWord>, family: Family): Map<Line, number> {
  const measured = new Map<Line, { size: number; weight: number }>();
  for (const line of pages.flatMap((page) => page.lines)) {
    const words = measurable(line.words);
    const weight = total(words.map(({ text }) => text.length));
    if (weight >= 3) measured.set(line, { size: fit(words, bold, family).size, weight });
  }

  let sizes: number[] = [];
  const weights: number[] = [];
  let left = [...measured.values()].filter(({ weight }) => weight >= 12);
  if (left.length === 0) left = [...measured.values()];
  const weigh = (group: typeof left) => total(group.map(({ weight }) => weight));
  while (left.length > 0) {
    const near = (size: number) => left.filter((other) => Math.abs(other.size / size - 1) <= 0.045);
    const group = left.map(({ size }) => near(size)).reduce((a, b) => (weigh(b) > weigh(a) ? b : a));
    sizes.push(roundSize(weightedQuantile(group.map(({ size, weight }) => ({ value: size, weight })), 0.5)));
    left = left.filter((other) => !group.includes(other));
    weights.push(weigh(group));
  }
  // One line that measures slightly off the size of everything else is that size.
  sizes = sizes.filter(
    (size, i) =>
      !sizes.some((other, k) => weights[k] > weights[i] * 15 && weights[i] < 40 && Math.abs(size - other) <= Math.min(1.2, other * 0.2)),
  );

  const result = new Map<Line, number>();
  for (const page of pages) {
    for (const line of page.lines) {
      const own = measured.get(line);
      if (own && sizes.length > 0) {
        result.set(line, sizes.reduce((a, b) => (Math.abs(b - own.size) < Math.abs(a - own.size) ? b : a)));
      }
    }
    // A lone number or a doubtful word takes the size of the text closest to it.
    const known = page.lines.filter((line) => result.has(line));
    for (const line of page.lines) {
      if (result.has(line)) continue;
      const distance = (other: Line) =>
        Math.abs(other.words[0].baseline - line.words[0].baseline) + (other.inTable === line.inTable ? 0 : 200);
      const nearest = known.length > 0 ? known.reduce((a, b) => (distance(b) < distance(a) ? b : a)) : undefined;
      result.set(line, nearest ? result.get(nearest)! : 11);
    }
  }
  return result;
}

/** People pick whole sizes far more often than halves. */
function roundSize(size: number): number {
  const whole = Math.round(size);
  return Math.abs(size - whole) <= 0.3 ? whole : Math.round(size * 2) / 2;
}

/* -------------------------------------------------------------- alignment */

/** The position most of `values` sit at, within SAME_EDGE. */
function commonest(values: number[]): number {
  const group = values
    .map((value) => values.filter((other) => Math.abs(other - value) <= SAME_EDGE / 2))
    .reduce((a, b) => (b.length > a.length ? b : a));
  return total(group) / group.length;
}

interface AlignedPage {
  page: ScanPage;
  lines: ScanWord[][];
  move: (x: number) => number;
}

/** Puts every page's text column in the same place and evens out its edges. */
function alignPages(pages: ScanPage[]): AlignedPage[] {
  const columns = pages.map((page) => {
    const long = page.lines
      .filter(({ words, inTable }) => !inTable && words.at(-1)!.x1 - words[0].x0 > page.width * 0.5)
      .map(({ words }) => ({ left: words[0].x0, right: words.at(-1)!.x1 }));
    if (long.length < 3) return null;
    return { left: commonest(long.map(({ left }) => left)), right: commonest(long.map(({ right }) => right)) };
  });
  const usable = columns.filter((column) => column !== null);
  const middle = (values: number[]) => [...values].sort((a, b) => a - b)[values.length >> 1];
  const left = usable.length > 0 ? middle(usable.map((column) => column.left)) : 0;
  const right = usable.length > 0 ? middle(usable.map((column) => column.right)) : 0;

  return pages.map((page, i) => {
    const column = columns[i];
    let move = (x: number) => x;
    if (column && Math.abs(column.left - left) < 40) {
      const stretch = (right - left) / (column.right - column.left);
      const scale = Math.abs(stretch - 1) <= 0.03 ? stretch : 1;
      move = (x) => left + (x - column.left) * scale;
    }
    const lines = page.lines.map(({ words }) => words.map((word) => ({ ...word, x0: move(word.x0), x1: move(word.x1) })));
    evenEdges(lines);
    // Measured text is never exactly as wide as typed text. Without some room, the
    // last word of a full line drops to a line of its own.
    page.lines.forEach(({ inTable }, k) => {
      const last = lines[k].at(-1)!;
      if (!inTable && last.x1 - lines[k][0].x0 > page.width * 0.5) last.x1 += 2;
    });
    return { page, lines, move };
  });
}

/** Gives stretches of text that start or end at nearly the same place the same edge. */
function evenEdges(lines: ScanWord[][]): void {
  const starts: ScanWord[] = [];
  const ends: ScanWord[] = [];
  for (const words of lines) {
    words.forEach((word, i) => {
      const gapBefore = i === 0 ? Infinity : word.x0 - words[i - 1].x1;
      const gapAfter = i === words.length - 1 ? Infinity : words[i + 1].x0 - word.x1;
      if (gapBefore > 14) starts.push(word);
      if (gapAfter > 14) ends.push(word);
    });
  }
  even(starts, 'x0');
  even(ends, 'x1');
}

function even(words: ScanWord[], edge: keyof Pick<Rect, 'x0' | 'x1'>): void {
  const sorted = [...words].sort((a, b) => a[edge] - b[edge]);
  for (let i = 0; i < sorted.length; ) {
    let end = i;
    while (end < sorted.length && sorted[end][edge] - sorted[i][edge] <= SAME_EDGE) end++;
    const group = sorted.slice(i, end);
    const shared = group[group.length >> 1][edge];
    for (const word of group) word[edge] = shared;
    i = end;
  }
}
