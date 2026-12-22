/**
 * The text of a PDF page as an editable slide: which words are the title, and
 * what the paragraphs below it are.
 *
 * Environment-neutral, so the verification script checks the same code the
 * browser runs. Paragraphs, lists and columns come from the analyser behind
 * PDF to Word; this only decides what each of them is on a slide.
 */

import type PptxGenJS from 'pptxgenjs';
import type { PDFPageProxy } from 'pdfjs-dist';
import { parseFontName, readPageContent, type OpsTable, type Shape, type TextRun } from '@/lib/pdf/page-content';
import { analyzeDocument, readPrintedLines, readRuledTables } from './pdf-to-docx/layout';
import type { Block, ParagraphBlock } from './pdf-to-docx/model';
import type { PrintedLine } from './sheet-layout';

export interface SlideLine {
  text: string;
  /** `row` is a line of a table, its cells separated by tabs. */
  kind: 'point' | 'numbered' | 'heading' | 'row';
}

export interface SlideText {
  /** Null when nothing on the page stands out as one. */
  title: string | null;
  body: SlideLine[];
}

interface Paragraph {
  text: string;
  size: number;
  bold: boolean;
  top: number;
  /** Baseline of the last line. */
  bottom: number;
  row: boolean;
}

/** Longer than this is a paragraph, whatever its size. */
const MAX_TITLE = 180;
/** What may stand above a title: a letterhead or a running header, not a text. */
const MAX_ABOVE_TITLE = 150;
/** How much larger than the body text a title is, at least. */
const LARGER = 1.15;

/* ------------------------------------------------------------------ reading */

interface PageText {
  width: number;
  height: number;
  runs: TextRun[];
  shapes: Shape[];
  /** Text running another way than the rest: a watermark, a label on its side. */
  aside: string[];
}

/**
 * Every word on the page, seen from the side most of it is written from.
 *
 * PDF to Word leaves out sideways text and the invisible layer of an OCR'd
 * scan, because the picture it places already shows them. A text slide has no
 * picture, so here they have to be kept.
 */
async function readText(page: PDFPageProxy, OPS: OpsTable): Promise<PageText> {
  const viewport = page.getViewport({ scale: 1 });
  // Fonts only get their names once this has read the page's operators.
  const { shapes } = await readPageContent(page, OPS);
  const { items } = await page.getTextContent();

  const placed = items.flatMap((item) => {
    if (!('str' in item) || item.str === '') return [];
    const [a, b, c, d, e, f] = item.transform as number[];
    const [x, y] = viewport.convertToViewportPoint(e, f);
    const [alongX, alongY] = viewport.convertToViewportPoint(e + a, f + b);
    const [upX, upY] = viewport.convertToViewportPoint(e + c, f + d);
    const size = Math.hypot(upX - x, upY - y);
    if (size < 1) return [];
    const angle = Math.round((Math.atan2(alongY - y, alongX - x) * 180) / Math.PI);

    let name: string | undefined;
    try {
      name = (page.commonObjs.get(item.fontName) as { name?: string } | undefined)?.name;
    } catch {
      name = undefined;
    }
    return [{ text: item.str, x, y, size, width: item.width, angle: (angle + 360) % 360, font: parseFontName(name) }];
  });

  const letters = new Map<number, number>();
  for (const { angle, text } of placed) letters.set(angle, (letters.get(angle) ?? 0) + text.trim().length);
  const main = [...letters].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 0;

  const cos = Math.cos((main * Math.PI) / 180);
  const sin = Math.sin((main * Math.PI) / 180);
  const turn = (x: number, y: number): [number, number] => [x * cos + y * sin, y * cos - x * sin];
  const corners = [turn(0, 0), turn(viewport.width, 0), turn(0, viewport.height), turn(viewport.width, viewport.height)];
  const left = Math.min(...corners.map(([x]) => x));
  const top = Math.min(...corners.map(([, y]) => y));

  const aside = new Map<string, string>();
  const runs: TextRun[] = [];
  for (const { text, x, y, size, width, angle, font } of placed) {
    if (angle !== main) {
      // Pieces on one line share their distance from it.
      const radians = (angle * Math.PI) / 180;
      const key = `${angle}|${Math.round((y * Math.cos(radians) - x * Math.sin(radians)) / 2)}`;
      aside.set(key, `${aside.get(key) ?? ''}${text}`);
      continue;
    }
    const [turnedX, turnedY] = turn(x, y);
    const x0 = turnedX - left;
    const baseline = turnedY - top;
    runs.push({
      text,
      x0,
      x1: x0 + width,
      baseline,
      top: baseline - 0.8 * size,
      bottom: baseline + 0.2 * size,
      size,
      font,
      color: '#000000',
    });
  }

  return {
    width: Math.max(...corners.map(([x]) => x)) - left,
    height: Math.max(...corners.map(([, y]) => y)) - top,
    runs,
    // On a page read from its side the rules are not where the turned text is.
    shapes: main === 0 ? shapes : [],
    aside: [...aside.values()].map(tidy).filter(Boolean),
  };
}

/** Control characters are not allowed in the file and make PowerPoint refuse it. */
function tidy(text: string): string {
  return text
    .replace(/[\u0000-\u0008\u000B-\u001F\uFFFE\uFFFF]/g, '')
    .replace(/[^\S\t]+/g, ' ')
    .replace(/ *\t */g, '\t')
    .trim();
}

/** Empty cells stay, so that what follows them is still in its own column. */
function joinCells(cells: string[]): string {
  return cells.map((cell) => tidy(cell).replaceAll('\t', ' ')).join('\t').replace(/\t+$/, '');
}

function toParagraph(block: ParagraphBlock): Paragraph {
  const text = tidy(block.runs.map((run) => run.text).join(''));
  const letters = (runs: ParagraphBlock['runs']) => runs.reduce((sum, run) => sum + run.text.trim().length, 0);
  return {
    text,
    size: block.size,
    bold: letters(block.runs.filter((run) => run.font.bold)) > letters(block.runs) * 0.8,
    top: block.firstBaseline - block.size,
    bottom: block.lastBaseline,
    row: false,
  };
}

/** Paragraphs in reading order; columns are read one after the other. */
function flatten(blocks: Block[]): Paragraph[] {
  return blocks.flatMap((block) => {
    if (block.kind === 'figure') return [];
    if (block.kind === 'table') return block.rows.flatMap((row) => row.cells.flatMap((cell) => flatten(cell.blocks)));
    const paragraph = toParagraph(block);
    return paragraph.text ? [paragraph] : [];
  });
}

/** Entries shorter than this, side by side, are a table and not columns of prose. */
const SHORT_ENTRY = 26;

/**
 * The lines of tables, which only make sense row by row. Reading them as
 * columns would put all the names before all the prices.
 */
function takeRows(runs: TextRun[]): { rows: Paragraph[]; rest: TextRun[] } {
  const sizeAt = (baseline: number) => runs.find((run) => Math.abs(run.baseline - baseline) < 1 && run.text.trim())?.size ?? 11;
  const lines = readPrintedLines(runs)
    .map((line) => ({ ...line, size: sizeAt(line.baseline), segments: line.segments.filter(({ text }) => text) }))
    .filter(({ segments }) => segments.length > 0);
  const isRow = ({ segments }: (typeof lines)[number]) =>
    segments.length > 2 || (segments.length === 2 && !LONE_MARKER.test(segments[0].text));

  const rows: Paragraph[] = [];
  const taken: number[] = [];
  for (let from = 0; from < lines.length; from++) {
    if (!isRow(lines[from])) continue;

    // The table goes on while lines are rows, or fill in cells of the row above.
    const table: { cells: { x0: number; x1: number; text: string }[]; line: (typeof lines)[number]; bottom: number }[] = [];
    let to = from;
    for (; to < lines.length; to++) {
      const line = lines[to];
      const row = table.at(-1);
      const near = row && line.baseline - row.bottom <= line.size * 1.6;
      const above = line.segments.map(({ x0, x1 }) => row?.cells.find((cell) => x0 < cell.x1 && x1 > cell.x0));
      if (row && near && line.segments[0].x0 > row.cells[0].x0 + 5 && above.every(Boolean)) {
        line.segments.forEach(({ text }, index) => {
          above[index]!.text += ` ${text}`;
        });
        row.bottom = line.baseline;
      } else if (isRow(line)) table.push({ cells: line.segments.map((segment) => ({ ...segment })), line, bottom: line.baseline });
      else break;
    }

    const lengths = lines.slice(from, to).flatMap(({ segments }) => segments.map(({ text }) => text.length)).sort((a, b) => a - b);
    if (lengths[Math.floor(lengths.length / 2)] < SHORT_ENTRY) {
      taken.push(...lines.slice(from, to).map(({ baseline }) => baseline));
      for (const { cells, line, bottom } of table) {
        rows.push({
          text: joinCells(cells.map(({ text }) => text)),
          size: line.size,
          bold: false,
          top: line.baseline - line.size,
          bottom,
          row: true,
        });
      }
    }
    from = to - 1;
  }
  return { rows, rest: runs.filter((run) => !taken.some((baseline) => Math.abs(run.baseline - baseline) < 2)) };
}

/** Rows of the tables drawn with lines, every cell complete however it wraps. */
function takeRuledRows(pageNumber: number, content: PageText): { rows: Paragraph[]; rest: TextRun[] } {
  const ruled = readRuledTables({ ...content, pageNumber, images: [] });
  if (!ruled) return { rows: [], rest: content.runs };

  const rows = ruled.tables.flatMap((table) => {
    const inRow = (index: number) => table.cells.filter(({ row, lines }) => row === index && lines.length > 0);
    const indices = Array.from({ length: table.rowCount }, (_, index) => index).filter((index) => inRow(index).length > 0);
    // Never more than one filled cell a row: a frame around ordinary text.
    const framed = indices.every((index) => inRow(index).length === 1);
    return indices.map((index): Paragraph => {
      const cells = Array.from({ length: table.columns.length - 1 }, () => '');
      for (const { column, lines } of inRow(index)) {
        cells[column] = lines.flatMap(({ segments }) => segments.map(({ text }) => text)).join(' ');
      }
      const lines = inRow(index).flatMap((cell) => cell.lines);
      return {
        text: framed ? tidy(cells.join(' ')) : joinCells(cells),
        size: 0,
        bold: false,
        top: Math.min(...lines.map(({ top }) => top)),
        bottom: Math.max(...lines.map(({ baseline }) => baseline)),
        row: !framed,
      };
    });
  });
  return { rows, rest: ruled.outside };
}

/** The distance between lines of a paragraph: the commonest one on the page, for each size. */
function linePitch(lines: PrintedLine[], runs: TextRun[]): (size: number) => number {
  const sizes = new Map(runs.filter((run) => run.text.trim()).map((run) => [Math.round(run.baseline), run.size]));
  const seen = new Map<number, Map<number, number>>();
  for (let i = 1; i < lines.length; i++) {
    const size = sizes.get(Math.round(lines[i].baseline));
    const gap = Math.round((lines[i].baseline - lines[i - 1].baseline) * 2) / 2;
    if (!size || size !== sizes.get(Math.round(lines[i - 1].baseline)) || gap < size || gap > size * 2.6) continue;
    const counts = seen.get(Math.round(size)) ?? new Map<number, number>();
    seen.set(Math.round(size), counts.set(gap, (counts.get(gap) ?? 0) + 1));
  }
  return (size) => {
    const [best] = [...(seen.get(Math.round(size)) ?? [])].sort((a, b) => b[1] - a[1] || b[0] - a[0]);
    // A distance seen only once may as well be the space between paragraphs.
    return best && best[1] >= 2 ? best[0] : size * 1.4;
  };
}

/**
 * PDF to Word starts a new paragraph whenever it is in doubt, which there looks
 * the same. On a slide every one of them gets a bullet, so lines that belong
 * together — double-spaced text above all — are joined here.
 */
function joinLines(paragraphs: Paragraph[], lines: PrintedLine[], pitch: (size: number) => number): Paragraph[] {
  const segments = lines.flatMap(({ baseline, segments: parts }) => parts.map((part) => ({ ...part, baseline })));
  const on = (baseline: number, matches: (text: string) => boolean) =>
    segments.find((segment) => Math.abs(segment.baseline - baseline) < 1.5 && segment.text && matches(segment.text));

  const out: Paragraph[] = [];
  for (const paragraph of paragraphs) {
    const previous = out.at(-1);
    const belongs = (() => {
      if (!previous || Math.abs(previous.size - paragraph.size) > 0.75 || previous.bold !== paragraph.bold) return false;
      const gap = paragraph.top + paragraph.size - previous.bottom;
      if (gap <= 0 || gap > Math.max(pitch(paragraph.size) * 1.12, paragraph.size * 1.3)) return false;
      if (BULLET.test(paragraph.text) || NUMBER.test(paragraph.text) || paragraph.text.includes('\t')) return false;
      if (/^\p{Ll}{2}/u.test(paragraph.text) && !/[.;:!?]$/.test(previous.text)) return true;

      const end = on(previous.bottom, (text) => previous.text.endsWith(text.slice(-10)));
      const start = on(paragraph.top + paragraph.size, (text) => paragraph.text.startsWith(text.slice(0, 10)));
      if (!end || !start) return false;
      const listed = BULLET.test(previous.text) || NUMBER.test(previous.text);
      if (start.x0 > end.x0 + 8 && !listed) return false;
      // A line that had room left for the next word ended on purpose.
      const right = Math.max(...segments.filter(({ x0 }) => Math.abs(x0 - end.x0) < 60).map(({ x1 }) => x1));
      const word = (paragraph.text.split(/\s/)[0].length + 1) * paragraph.size * 0.45;
      return end.x1 + word > right;
    })();

    if (previous && belongs) {
      previous.text += ` ${paragraph.text}`;
      previous.bottom = paragraph.bottom;
    } else out.push({ ...paragraph });
  }
  return out;
}

function readParagraphs(pageNumber: number, content: PageText): Paragraph[] {
  const ruled = takeRuledRows(pageNumber, content);
  const { rows, rest } = takeRows(ruled.rest);
  let paragraphs: Paragraph[] = [];
  if (rest.some((run) => run.text.trim() !== '')) {
    // Only the words: drawings and pictures would claim the labels inside them.
    const model = analyzeDocument([{ ...content, pageNumber, runs: rest, shapes: [], images: [] }]);
    const lines = readPrintedLines(rest);
    paragraphs = joinLines(flatten(model.pages[0].blocks), lines, linePitch(lines, rest));
  }
  for (const row of [...ruled.rows, ...rows].sort((a, b) => a.top - b.top)) {
    const next = paragraphs.findIndex(({ top }) => top > row.top);
    paragraphs.splice(next < 0 ? paragraphs.length : next, 0, row);
  }
  return paragraphs;
}

/* ----------------------------------------------------------------- deciding */

const PAGE_NUMBER = /^[-–—\s]*(?:(?:halaman|hal\.?|page)\s*)?(?:\d{1,4}(?:\s*(?:dari|of|\/)\s*\d{1,4})?|[ivxl]{1,7})[-–—\s]*$/i;
/** Bullets the slide draws itself, including the Symbol font's private code points. */
const BULLET = /^(?:[•●○◦▪■□➢➤►✓✔·*\uF000-\uF0FF]\s*|[-–]\s+)(?=\S)/;
/** A list marker set apart from its text by a wide indent. */
const LONE_MARKER = /^(?:[•●○◦▪■□➢➤►✓✔·*–\-\uF000-\uF0FF]|\(?(?:\d{1,3}(?:\.\d{1,3})*|[a-zA-Z]|[ivxIVX]{1,5})[.)]?)$/;
const NUMBER = /^\(?(?:\d{1,3}(?:\.\d{1,3})+[.)]?|(?:\d{1,3}|[a-zA-Z]|[ivxIVX]{1,5})[.)])\s+(?=\S)/;

/** The size most of the text is set in. */
function bodySize(paragraphs: Paragraph[]): number {
  const letters = new Map<number, number>();
  for (const { size, text } of paragraphs) if (size > 0) letters.set(size, (letters.get(size) ?? 0) + text.length);
  // On a tie the smaller one: with one line of each, the larger is the title.
  return [...letters].sort((a, b) => b[1] - a[1] || a[0] - b[0])[0]?.[0] ?? 11;
}

/** Where the title starts and ends, or null when the page opens with plain text. */
function findTitle(paragraphs: Paragraph[], pageHeight: number): [number, number] | null {
  const candidates: number[] = [];
  let above = 0;
  for (const [index, paragraph] of paragraphs.entries()) {
    if (above > MAX_ABOVE_TITLE || paragraph.top > pageHeight / 2) break;
    if (!paragraph.row && paragraph.text.length <= MAX_TITLE && /\p{L}{2}/u.test(paragraph.text)) candidates.push(index);
    above += paragraph.text.length;
  }
  if (candidates.length === 0) return null;

  // A short title can hold more letters than what little text is under it, so
  // the smallest text also counts as body when the page has hardly any.
  const total = paragraphs.reduce((sum, { text }) => sum + text.length, 0);
  const body = total < 2 * MAX_TITLE ? Math.min(...paragraphs.map(({ size }) => size).filter((size) => size > 0)) : bodySize(paragraphs);
  const largest = candidates.reduce((best, index) => (paragraphs[index].size > paragraphs[best].size + 0.5 ? index : best));
  let start: number;
  if (paragraphs[largest].size >= body * LARGER) start = largest;
  else {
    const bold = candidates.find((index) => paragraphs[index].bold);
    if (bold !== undefined && !paragraphs.every((paragraph) => paragraph.bold)) start = bold;
    // Without any emphasis, only a first line that is no sentence is a title.
    else if (candidates[0] === 0 && /^(?:\d+(?:\.\d+)+\.?\s+)?\p{Lu}[^\t]{0,79}(?<![.;:,])$/u.test(paragraphs[0].text)) start = 0;
    else return null;
  }

  // A title over several lines arrives as several paragraphs.
  let end = start + 1;
  let length = paragraphs[start].text.length;
  const emphasised = paragraphs[start].size >= body * LARGER || paragraphs[start].bold;
  while (end < paragraphs.length) {
    const previous = paragraphs[end - 1];
    const next = paragraphs[end];
    if (next.row || Math.abs(next.size - previous.size) > 0.75 || next.bold !== previous.bold) break;
    if (next.top + next.size - previous.bottom > next.size * 2.4 || BULLET.test(next.text) || NUMBER.test(next.text)) break;
    // Plain text only goes on in the title when it is plainly the same phrase.
    if (!emphasised && !/^\p{Ll}/u.test(next.text)) break;
    length += next.text.length + 1;
    if (length > MAX_TITLE) break;
    end++;
  }
  // What looked like a title was the start of a sentence.
  if (!emphasised && (length > MAX_TITLE || /[.;:,]$/.test(paragraphs[end - 1].text))) return null;
  return [start, end];
}

export async function readSlideText(page: PDFPageProxy, OPS: OpsTable): Promise<SlideText> {
  const content = await readText(page, OPS);
  const { height, aside } = content;
  const paragraphs = readParagraphs(page.pageNumber, content);
  // The deck numbers its own slides.
  const kept = paragraphs.filter(
    ({ text, top, bottom }) => !(PAGE_NUMBER.test(text) && (bottom < height * 0.1 || top > height * 0.9)),
  );

  const found = findTitle(kept, height);
  const [start, end] = found ?? [0, 0];
  const rest = [...kept.slice(0, start), ...kept.slice(end)];
  const normal = bodySize(rest);
  const allBold = rest.every(({ bold }) => bold);

  return {
    title: found ? kept.slice(start, end).map(({ text }) => text.replaceAll('\t', ' ')).join(' ') : null,
    body: [
      ...rest.map((paragraph): SlideLine => {
        const { text, row } = paragraph;
        if (row) return { text, kind: 'row' };
        if (BULLET.test(text)) return { text: text.replace(BULLET, ''), kind: 'point' };
        const stands = paragraph.size >= normal * LARGER || (paragraph.bold && !allBold);
        if (stands && text.length <= MAX_TITLE) return { text: text.replaceAll('\t', ' '), kind: 'heading' };
        const numbered = NUMBER.test(text);
        const line = numbered ? text.replace('\t', ' ') : text;
        return { text: line, kind: line.includes('\t') ? 'row' : numbered ? 'numbered' : 'point' };
      }),
      ...aside.map((text): SlideLine => ({ text, kind: 'point' })),
    ],
  };
}

/* ------------------------------------------------------------------ writing */

/** Inches, on a 10 × 5.625 slide. */
const LEFT = 0.6;
const WIDTH = 8.8;
const BOTTOM = 5.35;
const POINTS = 72;
/** PowerPoint keeps 0.1 inch free on either side of a text box, 0.05 above and below. */
const INSET = 0.2;
/** Line height, for each point of its size. */
const LINE = 1.23;
/** Space below a line, for each point of its size. */
const AFTER = 0.3;
const AFTER_ROW = 0.05;
/** Average letter width of the deck's font, for each point of its size. */
const LETTER = 0.49;

/** Letters of the average width that fit on a line, less the indent of a bullet. */
const lettersPerLine = (size: number, letter: number) => ((WIDTH - INSET) * POINTS - size) / (size * letter);

/** The largest size at which the lines, given in letters, fit the box. */
function fit(lines: { length: number; after: number }[], heightInches: number, largest: number, smallest: number, letter: number): number {
  const room = (heightInches - INSET / 2) * POINTS;
  for (let size = largest; size > smallest; size -= 0.5) {
    const perLine = lettersPerLine(size, letter);
    const used = lines.reduce((sum, { length, after }) => sum + (Math.ceil(length / perLine) * LINE + after) * size, 0);
    if (used <= room) return size;
  }
  return smallest;
}

/** One long cell must not push the columns after it off the slide. */
const WIDEST_CELL = 40;
/** With only one more column, as in a table of contents, there is room. */
const WIDEST_OF_TWO = 90;
/** Letters to PowerPoint's own stop, an inch apart, past the last of ours. */
const TAB = 10;

/** Where the columns of each table start, in letters; nothing for other lines. */
function columnStarts(body: SlideLine[]): (number[] | null)[] {
  const starts: (number[] | null)[] = [];
  for (let from = 0; from < body.length; ) {
    let to = from;
    while (to < body.length && body[to].kind === 'row') to++;
    if (to === from) {
      starts.push(null);
      from++;
      continue;
    }
    const table = body.slice(from, to).map(({ text }) => text.split('\t'));
    const count = Math.max(...table.map((cells) => cells.length));
    const widest = count > 2 ? WIDEST_CELL : WIDEST_OF_TWO;
    const columns: number[] = [];
    for (let column = 0, start = 0; column < count; column++) {
      start += Math.min(widest, Math.max(...table.map((cells) => (cells[column] ?? '').length))) + 3;
      columns.push(start);
    }
    for (const _ of table) starts.push(columns);
    from = to;
  }
  return starts;
}

/** How far a line reaches: each tab goes to the next stop its text has not passed. */
function lineLength(text: string, stops: number[] | null): number {
  const [first, ...rest] = text.split('\t');
  return rest.reduce(
    (reached, cell) => (stops?.find((stop) => stop > reached) ?? reached + TAB) + cell.length,
    first.length,
  );
}

/**
 * One page, one slide, and every word on it: a full page gets smaller letters
 * rather than losing its end.
 */
export function addTextSlide(pptx: PptxGenJS, { title, body }: SlideText, pageNumber: number): void {
  const slide = pptx.addSlide();
  slide.background = { color: 'FFFFFF' };

  if (title === null && body.length === 0) {
    slide.addText(`Halaman ${pageNumber} tidak memuat teks`, {
      x: LEFT, y: 0.5, w: WIDTH, h: 0.8, fontSize: 16, color: '696969', italic: true,
    });
    return;
  }

  let y = 0.4;
  if (title !== null) {
    const size = fit([{ length: title.length, after: 0 }], 0.95, 24, 14, 0.54);
    const height = Math.ceil(title.length / lettersPerLine(size, 0.54)) * size * LINE / POINTS + 0.15;
    slide.addText(title, { x: LEFT, y, w: WIDTH, h: height, fontSize: size, bold: true, color: '141413', valign: 'top' });
    y += height + 0.1;
  }

  if (body.length > 0) {
    const starts = columnStarts(body);
    const size = fit(
      body.map(({ text, kind }, index) => ({
        length: lineLength(text, starts[index]),
        after: kind === 'row' ? AFTER_ROW : AFTER,
      })),
      BOTTOM - y,
      14,
      4,
      LETTER,
    );
    slide.addText(
      body.map(({ text, kind }, index) => ({
        text,
        options: {
          bullet: kind === 'point' ? { indent: size } : false,
          bold: kind === 'heading',
          color: kind === 'heading' ? '141413' : '555555',
          breakLine: index < body.length - 1,
          // The last row of a table keeps its distance from the text below.
          paraSpaceAfter: size * (kind === 'row' && body[index + 1]?.kind === 'row' ? AFTER_ROW : AFTER),
          tabStops: starts[index]?.slice(0, -1).map((start) => ({ position: (start * size * LETTER) / POINTS, alignment: 'l' as const })),
        },
      })),
      { x: LEFT, y, w: WIDTH, h: BOTTOM - y, fontSize: size, valign: 'top' },
    );
  }
}
