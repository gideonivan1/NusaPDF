/**
 * How wide a table's columns are. Word keeps the widths it settled on in the
 * file (`w:tblGrid`), but works them out anew when it opens it: from what the
 * cells and the table ask for, and from what is in the cells. Other programs
 * often leave a grid that says something else. Every rule here was measured
 * against Word.
 */

import type { TableWidth } from './styles';

/** Cells across several columns, or one; widths include the cell's margins. */
export interface CellWidth {
  from: number;
  to: number;
  /** The least its content needs: the longest word, picture or table. */
  min: number;
  /** What the content takes on one line. */
  max: number;
  /** Its margins alone. */
  bare: number;
  /** Space around the cell (cell spacing), which the width it asks for leaves out. */
  gap?: number;
  asked?: TableWidth;
}

/** What a column asks for: a part of the table, a width, or room for its content. */
interface Column {
  kind: 'pct' | 'points' | 'auto';
  /** Part of the table, 0–1. */
  part: number;
  /** Space around its cells, which a part of the table and what is left of it leave out. */
  gap: number;
  /** Room its text cannot do without at all: the margins. */
  floor: number;
  min: number;
  want: number;
}

/** Up to this far from the file's grid, the grid is right: widths in it are rounded, and its borders are left out of some. */
const SETTLED = 1;
/** The same where text decides, as a part of the table: our fonts are not quite Word's. */
const SETTLED_TEXT = 0.01;
/** A column of fixed width keeps this much beside its margins. */
const FIXED_LEAST = 1;
/** And is this wide where nothing says how wide. */
const FIXED_UNKNOWN = 18;

const sum = (values: number[]) => values.reduce((total, value) => total + value, 0);
const add = (columns: Column[], key: 'min' | 'want' | 'part' | 'floor' | 'gap') => sum(columns.map((column) => column[key]));

const points = (width: TableWidth | undefined) => (width?.type === 'points' && width.value > 0 ? width.value : 0);
const askedPoints = (cell: CellWidth) => (points(cell.asked) > 0 ? points(cell.asked) + (cell.gap ?? 0) : 0);
const part = (width: TableWidth | undefined) => (width?.type === 'pct' && width.value > 0 ? width.value : 0);

/** The needs of every column, those of cells across several shared out among them. */
export function columnNeeds(count: number, cells: CellWidth[]): Column[] {
  const columns = Array.from({ length: count }, (): Column => ({ kind: 'auto', part: 0, gap: 0, floor: 0, min: 0, want: 0 }));
  const content = columns.map(() => 0);
  const wide: CellWidth[] = [];
  /** Columns some cell has to itself; the others are nothing until a common cell sizes them. */
  const alone = new Set<Column>();
  for (const cell of cells) {
    const column = columns[cell.from];
    if (cell.to - cell.from !== 1) {
      if (cell.to > cell.from) wide.push(cell);
      continue;
    }
    alone.add(column);
    column.gap = Math.max(column.gap, cell.gap ?? 0);
    column.floor = Math.max(column.floor, cell.bare);
    column.min = Math.max(column.min, cell.min);
    column.want = Math.max(column.want, askedPoints(cell));
    column.part = Math.max(column.part, part(cell.asked));
    content[cell.from] = Math.max(content[cell.from], cell.max);
  }
  columns.forEach((column, at) => {
    column.kind = column.part > 0 ? 'pct' : column.want > 0 || !alone.has(column) ? 'points' : 'auto';
    column.want = Math.max(column.min, column.kind === 'points' ? column.want : content[at]);
  });

  // The widths asked for set the columns' edges from left to right.
  for (const cell of wide.slice().sort((a, b) => a.to - b.to || a.from - b.from)) {
    if (points(cell.asked) > 0) wantMore(columns.slice(cell.from, cell.to), askedPoints(cell));
  }
  wide.sort((a, b) => a.to - a.from - (b.to - b.from) || a.from - b.from);
  for (const cell of wide) {
    const own = columns.slice(cell.from, cell.to);
    if (part(cell.asked)) sharePart(own, part(cell.asked));
    needMore(own, cell.min);
    if (!cell.asked?.value) growTo(own, cell.max);
  }
  return columns;
}

/** Columns whose common cell needs more than they do share it out by the sum of what they need and want. */
function needMore(own: Column[], need: number) {
  const [least, wanted] = [add(own, 'min'), add(own, 'want')];
  if (need <= least) return;
  if (need > wanted) {
    for (const column of own) {
      const share = least + wanted > 0 ? (need * (column.min + column.want)) / (least + wanted) : need / own.length;
      column.min = Math.max(column.min, share);
      column.want = Math.max(column.want, share);
    }
    return;
  }
  // They want enough as it is: each adds the same to its least, up to what it wants.
  for (let round = 0; round < own.length; round++) {
    const open = own.filter((column) => column.min < column.want - 1e-6);
    const left = need - add(own, 'min');
    if (open.length === 0 || left < 1e-6) break;
    for (const column of open) column.min = Math.min(column.want, column.min + left / open.length);
  }
}

/**
 * The common cell of these columns asks for more than they do: the last takes
 * the rest where the ones before it are sized too, otherwise all grow alike.
 */
function wantMore(own: Column[], want: number) {
  const rest = want - add(own, 'want');
  if (rest <= 0) return;
  if (own.slice(0, -1).some((column) => column.kind === 'auto')) return growTo(own, want);
  const last = own[own.length - 1];
  last.want += rest;
  if (last.kind === 'auto') last.kind = 'points';
}

function growTo(own: Column[], want: number) {
  const now = add(own, 'want');
  if (want <= now) return;
  for (const column of own) column.want = now > 0 ? (column.want * want) / now : want / own.length;
}

/** A part of the table asked for by the common cell of these columns, less what they ask for themselves. */
function sharePart(own: Column[], asked: number) {
  const open = own.filter((column) => column.kind !== 'pct');
  const rest = asked - add(own, 'part');
  if (open.length === 0 || rest <= 0) return;
  const wanted = add(open, 'want');
  for (const column of open) {
    column.kind = 'pct';
    column.part = wanted > 0 ? (rest * column.want) / wanted : rest / open.length;
  }
}

/** How wide a table would be that says nothing about it. */
export function naturalWidth(columns: Column[]): number {
  const gaps = add(columns, 'gap');
  const parts = columns.filter((column) => column.kind === 'pct');
  const others = add(columns, 'want') - gaps - add(parts, 'want') + add(parts, 'gap');
  const rest = 1 - add(parts, 'part');
  // Wide enough for each part to hold its content, and for the others to fit in what the parts leave.
  return gaps + Math.max(add(columns, 'min') - gaps, rest > 0.001 ? others / rest : others, ...parts.map((column) => (column.want - column.gap) / column.part));
}

/** Shares `total` out among the columns. */
export function shareOut(columns: Column[], total: number): number[] {
  const least = add(columns, 'min');
  if (total <= least) {
    // Not even the least fits: words break, down to the cells' margins.
    const floor = add(columns, 'floor');
    if (least - floor < 1e-6 || total <= floor) return columns.map((column) => (least > 0 ? (column.min * total) / least : total / columns.length));
    return columns.map((column) => column.floor + ((column.min - column.floor) * (total - floor)) / (least - floor));
  }
  const gaps = add(columns, 'gap');
  let parts = 1;
  const out = columns.map((column) => {
    if (column.kind !== 'pct') return column.want;
    const own = Math.min(column.part, parts);
    parts -= own;
    return Math.max(column.min, own * (total - gaps) + column.gap);
  });
  const kinds = (['auto', 'points', 'pct'] as const).map((kind) => columns.flatMap((column, at) => (column.kind === kind ? [at] : [])));
  let left = total - sum(out);
  if (left >= 0) {
    // What is left goes to the columns that ask for nothing, or else to those that ask for a width.
    const takers = kinds.find((kind) => kind.some((at) => out[at] > 0)) ?? columns.map((_, at) => at);
    const share = takers.map((at) => Math.max(0, out[at] - columns[at].gap));
    takers.forEach((at, index) => (out[at] += sum(share) > 0 ? (left * share[index]) / sum(share) : left / takers.length));
    return out;
  }
  // In the same order they give way, each kind by what it has to spare.
  for (const kind of kinds) {
    const spare = sum(kind.map((at) => out[at] - columns[at].min));
    if (spare <= 0) continue;
    const share = Math.min(1, -left / spare);
    for (const at of kind) out[at] -= share * (out[at] - columns[at].min);
    left += share * spare;
    if (left > -1e-6) break;
  }
  return out;
}

/** The grid of the file where the widths worked out come down to the same. */
function settle(grid: number[], widths: number[], slack: number): number[] {
  let apart = 0;
  let off = 0;
  grid.forEach((width, at) => {
    off += widths[at] - width;
    apart = Math.max(apart, Math.abs(off), Math.abs(widths[at] - width));
  });
  return apart <= slack ? grid : widths;
}

/** The columns of a table that fits them to its content, in `room` points. */
export function fittedGrid(grid: number[], cells: CellWidth[], width: TableWidth | undefined, room: number): number[] {
  const columns = columnNeeds(grid.length, cells);
  const asked = points(width) || part(width) * room;
  // A table may grow past the width it asks for, but then not past its room.
  const total = asked ? Math.max(asked, Math.min(add(columns, 'min'), room)) : Math.min(naturalWidth(columns), room);
  const text = columns.some((column) => column.kind === 'auto' || column.want === column.min);
  return settle(grid, shareOut(columns, total), text ? Math.max(SETTLED, SETTLED_TEXT * total) : SETTLED);
}

/** The columns of a table of fixed widths. Content does not count, and a cell that asks for nothing asks for its part of the grid. */
export function fixedGrid(grid: number[], cells: CellWidth[], width: TableWidth | undefined, room: number): number[] {
  const columns = columnNeeds(
    grid.length,
    cells.map((cell) => {
      const least = cell.bare + FIXED_LEAST;
      const own = sum(grid.slice(cell.from, cell.to));
      const asked = cell.asked?.value ? cell.asked : { type: 'points' as const, value: own || Math.max(least, FIXED_UNKNOWN * (cell.to - cell.from)) };
      return { ...cell, min: least, max: least, asked, gap: cell.asked?.value ? cell.gap : 0 };
    }),
  );
  const asked = points(width) || part(width) * room;
  return settle(grid, shareOut(columns, asked || naturalWidth(columns)), SETTLED);
}
