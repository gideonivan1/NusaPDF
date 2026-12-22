/**
 * Lays a page out as a worksheet: ruled tables cell for cell, text set in columns
 * without rules split where the white space runs down the page, and everything
 * else one printed line per row.
 *
 * Digital pages and scans both arrive here, once their text has been gathered
 * into printed lines. Positions are in points, y growing downward.
 */
import { readNumber } from './numbers';
import type { CellDraft, SheetDraft } from './xlsx';

/** Text with a wide gap on either side. */
export interface Segment {
  x0: number;
  x1: number;
  text: string;
  /** To be checked by the reader. */
  marked?: boolean;
}

export interface PrintedLine {
  top: number;
  baseline: number;
  /** Left to right, at least one. */
  segments: Segment[];
}

export interface RuledCell {
  row: number;
  column: number;
  rowSpan: number;
  columnSpan: number;
  lines: PrintedLine[];
  /** Holds something that could not be read. */
  unread?: boolean;
}

export interface RuledTable {
  top: number;
  rowCount: number;
  /** Column boundaries, left to right. */
  columns: number[];
  cells: RuledCell[];
}

export type SheetLayout = Required<Omit<SheetDraft, 'name'>>;

/** Fewer aligned lines than this may be a coincidence. */
const MIN_ROWS = 3;
/** In characters; Excel's own default is a little over eight. */
const MIN_WIDTH = 9;
/** Widest column before text wraps. */
const MAX_WIDTH = 60;

export function layOutSheet(lines: PrintedLine[], tables: RuledTable[]): SheetLayout {
  const sheet: SheetLayout = { rows: [], merges: [], widths: [] };
  let from = 0;
  for (const table of [...tables].sort((a, b) => a.top - b.top)) {
    let to = from;
    while (to < lines.length && lines[to].top < table.top) to++;
    addText(sheet, lines.slice(from, to));
    addTable(sheet, table);
    from = to;
  }
  addText(sheet, lines.slice(from));
  return sheet;
}

function widen(sheet: SheetLayout, column: number, characters: number): void {
  while (sheet.widths.length <= column) sheet.widths.push(MIN_WIDTH);
  sheet.widths[column] = Math.min(MAX_WIDTH, Math.max(sheet.widths[column], characters + 2));
}

function draftOf(segments: Segment[]): CellDraft {
  return { text: textOf(segments), marked: segments.some(({ marked }) => marked) || undefined };
}

const textOf = (segments: Segment[]) => segments.map(({ text }) => text).join(' ');

/* ----------------------------------------------------------------- text */

function addText(sheet: SheetLayout, lines: PrintedLine[]): void {
  if (lines.length === 0) return;
  if (sheet.rows.length > 0) sheet.rows.push([]);

  for (let i = 0; i < lines.length; ) {
    const region = columnsFrom(lines, i);
    if (!region) {
      sheet.rows.push([draftOf(lines[i].segments)]);
      i++;
      continue;
    }
    for (const { segments } of lines.slice(i, region.end)) {
      const cells = distribute(segments, region.starts).map(draftOf);
      if (segments.length > 1) cells.forEach(({ text }, column) => widen(sheet, column, text.length));
      sheet.rows.push(cells);
    }
    i = region.end;
  }
}

/** Sorts segments into the columns they start in. */
function distribute(segments: Segment[], starts: number[]): Segment[][] {
  const cells: Segment[][] = starts.map(() => []);
  for (const segment of segments) {
    cells[Math.max(0, starts.findLastIndex((start) => segment.x0 >= start - 1))].push(segment);
  }
  return cells;
}

/**
 * Where columns start in the lines from `begin` on, and where they stop, if the
 * lines are set in columns at all. A line of its own in between is usually a cell
 * that wrapped.
 */
function columnsFrom(lines: PrintedLine[], begin: number): { starts: number[]; end: number } | null {
  if (lines[begin].segments.length < 2) return null;
  let end = begin;
  for (let i = begin; i < lines.length && i - end <= 2; i++) if (lines[i].segments.length > 1) end = i + 1;
  const split = lines.slice(begin, end).filter(({ segments }) => segments.length > 1);
  if (split.length < MIN_ROWS) return null;

  // A column starts after white space that nearly every line leaves open.
  const edges = split
    .flatMap(({ segments }) => segments)
    .flatMap(({ x0, x1 }) => [[x0, 1], [x1, -1]])
    .sort((a, b) => a[0] - b[0] || a[1] - b[1]);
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

/* --------------------------------------------------------------- tables */

function addTable(sheet: SheetLayout, { rowCount, columns, cells: ruled }: RuledTable): void {
  if (sheet.rows.length > 0) sheet.rows.push([]);
  const cells = ruled.flatMap((cell) => splitAcross(cell, columns));

  // Where the body has upright rules only, one ruled row holds many printed ones.
  const bands = Array.from({ length: rowCount }, (_, row) => printedRows(cells.filter((cell) => cell.row === row)));
  const starts = [sheet.rows.length];
  for (const band of bands) starts.push(starts.at(-1)! + band.length);

  // Cells hidden by a merge still carry its outer borders.
  const columnCount = columns.length - 1;
  const grid = Array.from({ length: starts[rowCount] - starts[0] }, () =>
    Array.from({ length: columnCount }, (): CellDraft => ({ text: '', bordered: true })),
  );
  const put = (row: number, { column, columnSpan, unread }: RuledCell, lines: PrintedLine[]) => {
    const width = columns[column + columnSpan] - columns[column];
    grid[row - starts[0]][column] = {
      text: joinLines(lines, width),
      bordered: true,
      marked: unread || lines.some(({ segments }) => segments.some(({ marked }) => marked)) || undefined,
    };
    if (columnSpan === 1) widen(sheet, column, Math.max(0, ...lines.map(({ segments }) => textOf(segments).length)));
  };

  const taken = new Set<string>();
  for (const cell of cells) {
    const { row, column, rowSpan, columnSpan, lines } = cell;
    const band = bands[row];
    const split = rowSpan === 1 && band.length > 1 && (columnSpan === 1 || lines.length > 1);
    if (split) {
      band.forEach((start, k) => {
        const until = band[k + 1] ?? Infinity;
        put(starts[row] + k, cell, lines.filter(({ baseline }) => (k === 0 || baseline >= start) && baseline < until));
      });
      continue;
    }

    put(starts[row], cell, lines);
    const [top, bottom] = [starts[row], starts[row + rowSpan]];
    const covered: string[] = [];
    for (let r = top; r < bottom; r++) for (let c = column; c < column + columnSpan; c++) covered.push(`${r},${c}`);
    // Excel calls a workbook with overlapping merges damaged.
    if (covered.length > 1 && !covered.some((key) => taken.has(key))) {
      sheet.merges.push({ row: top, column, rowSpan: bottom - top, columnSpan });
      for (const key of covered) taken.add(key);
    }
  }
  sheet.rows.push(...grid);
}

/**
 * A missing rule makes neighbouring cells look like one. Text standing in two of
 * its columns at once shows that they are not.
 */
function splitAcross(cell: RuledCell, columns: number[]): RuledCell[] {
  if (cell.columnSpan === 1) return [cell];
  const starts = columns.slice(cell.column, cell.column + cell.columnSpan);
  const columnOf = ({ x0, x1 }: Segment) => starts.findLastIndex((start) => (x0 + x1) / 2 >= start);
  const apart = cell.lines.some(({ segments }) => new Set(segments.map(columnOf)).size > 1);
  if (!apart) return [cell];

  return starts.map((_, k) => ({
    ...cell,
    column: cell.column + k,
    columnSpan: 1,
    lines: cell.lines
      .map((line) => ({ ...line, segments: line.segments.filter((segment) => Math.max(0, columnOf(segment)) === k) }))
      .filter(({ segments }) => segments.length > 0),
  }));
}

/**
 * Where each printed row starts within one ruled row. Text wraps, so its lines
 * prove nothing, but a number never does: a cell with a number on every line
 * holds that many rows.
 */
function printedRows(cells: RuledCell[]): number[] {
  const columns = cells
    .filter(({ rowSpan, lines }) => rowSpan === 1 && lines.length > 1)
    .filter(({ lines }) => lines.every(({ segments }) => readNumber(textOf(segments), ',') !== null))
    .map(({ lines }) => lines);
  if (columns.length === 0) return [-Infinity];
  const longest = columns.reduce((a, b) => (b.length > a.length ? b : a));
  // A little slack, as text beside a number may sit slightly higher.
  return longest.map(({ baseline, top }) => baseline - (baseline - top) * 0.4);
}

/** Lines wrapped by the width of the cell become one; deliberate breaks stay. */
function joinLines(lines: PrintedLine[], width: number): string {
  let text = '';
  lines.forEach(({ segments }, i) => {
    const line = textOf(segments);
    if (i > 0) {
      const before = lines[i - 1].segments;
      const used = before.at(-1)!.x1 - before[0].x0;
      const [word] = segments[0].text.split(' ', 1);
      const next = ((segments[0].x1 - segments[0].x0) * word.length) / segments[0].text.length;
      text += used + next < width * 0.75 ? '\n' : ' ';
    }
    text += line;
  });
  return text;
}
