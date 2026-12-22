/**
 * Lays a measured scan out as a worksheet: ruled tables cell for cell, text set
 * in columns without rules split where the white space runs down the page, and
 * everything else one line per row.
 */
import type { CellDraft, SheetDraft } from '../office/xlsx';
import type { ScanPage, ScanTable, ScanWord } from './scan-page';

type Sheet = Required<Omit<SheetDraft, 'name'>>;
/** Words that belong together, with a wide gap on either side. */
interface Segment {
  x0: number;
  x1: number;
  words: ScanWord[];
}

/** A gap this many times the height of the letters separates columns. */
const WIDE_GAP = 1.5;
/** Fewer aligned lines than this may be a coincidence. */
const MIN_ROWS = 3;
/** Widest column, in characters, before text wraps. */
const MAX_WIDTH = 60;

export function buildScanSheet(page: ScanPage, { markUncertain }: { markUncertain: boolean }): Sheet {
  const sheet: Sheet = { rows: [], merges: [], widths: [] };
  const draft = (words: ScanWord[]): CellDraft => ({
    text: words.map(({ text }) => text).join(' '),
    marked: (markUncertain && words.some(({ uncertain }) => uncertain)) || undefined,
  });
  const widen = (column: number, characters: number) => {
    for (let c = sheet.widths.length; c <= column; c++) sheet.widths.push(9);
    sheet.widths[column] = Math.min(MAX_WIDTH, Math.max(sheet.widths[column], characters + 2));
  };
  const separate = () => {
    if (sheet.rows.length > 0) sheet.rows.push([]);
  };

  const addText = (rows: Segment[][]) => {
    if (rows.length === 0) return;
    separate();
    for (let i = 0; i < rows.length; ) {
      const region = columnsFrom(rows, i);
      if (!region) {
        sheet.rows.push([draft(rows[i].flatMap(({ words }) => words))]);
        i++;
        continue;
      }
      for (const segments of rows.slice(i, region.end)) {
        const cells: ScanWord[][] = region.starts.map(() => []);
        for (const segment of segments) {
          const column = region.starts.findLastIndex((start) => segment.x0 >= start - 1);
          cells[Math.max(0, column)].push(...segment.words);
        }
        const drafts = cells.map(draft);
        if (segments.length > 1) drafts.forEach(({ text }, column) => widen(column, text.length));
        sheet.rows.push(drafts);
      }
      i = region.end;
    }
  };

  const addTable = (table: ScanTable) => {
    separate();
    const top = sheet.rows.length;
    // Cells hidden by a merge still carry its outer borders.
    const grid = Array.from({ length: table.rowCount }, () =>
      Array.from({ length: table.columnCount }, (): CellDraft => ({ text: '', bordered: true })),
    );
    for (const { row, column, rowSpan, columnSpan, rect, lines } of table.cells) {
      const text = joinLines(lines, rect.x1 - rect.x0);
      const unread =
        lines.length === 0 &&
        page.pictures.some(({ x0, y0, x1, y1 }) => {
          const [x, y] = [(x0 + x1) / 2, (y0 + y1) / 2];
          return x > rect.x0 && x < rect.x1 && y > rect.y0 && y < rect.y1;
        });
      const doubtful = unread || lines.flat().some(({ uncertain }) => uncertain);
      grid[row][column] = { text, bordered: true, marked: (markUncertain && doubtful) || undefined };
      if (rowSpan > 1 || columnSpan > 1) sheet.merges.push({ row: top + row, column, rowSpan, columnSpan });
      if (columnSpan === 1) {
        widen(column, Math.max(0, ...lines.map((words) => words.map((word) => word.text).join(' ').length)));
      }
    }
    sheet.rows.push(...grid);
  };

  const rows = rowsOf(page);
  let from = 0;
  for (const table of page.tables) {
    const next = rows.findIndex(([{ words }], i) => i >= from && words[0].y0 >= table.y0);
    const to = next < 0 ? rows.length : next;
    addText(rows.slice(from, to));
    addTable(table);
    from = to;
  }
  addText(rows.slice(from));
  return sheet;
}

/** Lines wrapped by the width of the cell become one; deliberate breaks stay. */
function joinLines(lines: ScanWord[][], width: number): string {
  let text = '';
  lines.forEach((words, i) => {
    if (i > 0) {
      const before = lines[i - 1];
      const used = before.at(-1)!.x1 - before[0].x0;
      const fits = used + (words[0].x1 - words[0].x0) < width * 0.75;
      text += fits ? '\n' : ' ';
    }
    text += words.map((word) => word.text).join(' ');
  });
  return text;
}

/** The text outside the tables, as printed lines cut at their wide gaps. */
function rowsOf({ lines, digital }: ScanPage): Segment[][] {
  const words = lines.filter(({ inTable }) => !inTable).flatMap((line) => line.words);
  for (const { text, x0, x1, top, bottom, baseline } of digital) {
    if (text.trim()) words.push({ text: text.trim(), uncertain: false, x0, x1, y0: top, y1: bottom, baseline, stem: 0 });
  }

  // OCR hands over each column by itself, so lines have to be found again.
  const rows: ScanWord[][] = [];
  for (const word of words.sort((a, b) => a.baseline - b.baseline)) {
    const row = rows.at(-1);
    const tall = word.y1 - word.y0;
    if (row && word.baseline - row[0].baseline < Math.max(3, tall * 0.5)) row.push(word);
    else rows.push([word]);
  }

  return rows.map((row) => {
    row.sort((a, b) => a.x0 - b.x0);
    const heights = row.map(({ y0, y1 }) => y1 - y0).sort((a, b) => a - b);
    const gap = heights[heights.length >> 1] * WIDE_GAP;
    const segments: Segment[] = [];
    for (const word of row) {
      const last = segments.at(-1);
      if (last && word.x0 - last.x1 < gap) {
        last.words.push(word);
        last.x1 = Math.max(last.x1, word.x1);
      } else segments.push({ x0: word.x0, x1: word.x1, words: [word] });
    }
    return segments;
  });
}

/**
 * Where columns start in the lines from `begin` on, and where they stop, if the
 * lines are set in columns at all. A line of its own in between is usually a cell
 * that wrapped.
 */
function columnsFrom(rows: Segment[][], begin: number): { starts: number[]; end: number } | null {
  if (rows[begin].length < 2) return null;
  let end = begin;
  for (let i = begin; i < rows.length && i - end <= 2; i++) if (rows[i].length > 1) end = i + 1;
  const split = rows.slice(begin, end).filter((segments) => segments.length > 1);
  if (split.length < MIN_ROWS) return null;

  // A column starts after white space that nearly every line leaves open.
  const edges = split.flat().flatMap(({ x0, x1 }) => [[x0, 1], [x1, -1]]).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const stray = Math.floor(split.length * 0.1);
  const starts: number[] = [];
  let covering = 0;
  let open = true;
  for (const [x, step] of edges) {
    covering += step;
    if (covering <= stray) open = true;
    else if (open) {
      starts.push(x);
      open = false;
    }
  }
  return starts.length > 1 ? { starts, end } : null;
}
