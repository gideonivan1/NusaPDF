/**
 * How wide a table's columns are when the widths in the file do not hold:
 * something in a cell is too wide for it (a table, a picture, a long word), or
 * the table is asked to be of another width. Every rule here was measured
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
  asked?: TableWidth;
}

/** Widths in the file are rounded, and fonts are not quite Word's. */
const TOLERANCE = 0.3;
/** How near a table is to the width it asks for: Word leaves its borders out of some of them. */
const SETTLED = 1;

const sum = (values: number[]) => values.reduce((total, value) => total + value, 0);

/** The width a table or cell asks for, points; undefined where it leaves that to its content. */
export function askedWidth(width: TableWidth | undefined, whole: number): number | undefined {
  if (!width || width.value <= 0) return undefined;
  return width.type === 'pct' ? width.value * whole : width.value;
}

/**
 * The least and the wanted width of every column. A cell across several
 * columns that needs more than they do shares it out among them by the sum of
 * both widths.
 */
export function columnNeeds(grid: number[], cells: CellWidth[], whole: number): { floor: number[]; min: number[]; want: number[] } {
  const floor = grid.map(() => 0);
  const min = grid.map(() => 0);
  const asked = grid.map(() => 0);
  const content = grid.map(() => 0);
  const alone = new Set<number>();
  const wide: CellWidth[] = [];
  for (const cell of cells) {
    if (cell.to - cell.from !== 1) {
      if (cell.to > cell.from) wide.push(cell);
      continue;
    }
    alone.add(cell.from);
    floor[cell.from] = Math.max(floor[cell.from], cell.bare);
    min[cell.from] = Math.max(min[cell.from], cell.min);
    content[cell.from] = Math.max(content[cell.from], cell.max);
    asked[cell.from] = Math.max(asked[cell.from], askedWidth(cell.asked, whole) ?? 0);
  }
  const want = grid.map((width, at) => Math.max(min[at], asked[at] || (alone.has(at) ? content[at] : width)));
  wide.sort((a, b) => a.to - a.from - (b.to - b.from));
  for (const { from, to, min: need, max, asked: width } of wide) {
    const least = sum(min.slice(from, to));
    const wanted = sum(want.slice(from, to));
    if (need > wanted) {
      const shares = min.slice(from, to).map((value, index) => (need * (value + want[from + index])) / (least + wanted));
      shares.forEach((share, index) => {
        min[from + index] = Math.max(min[from + index], share);
        want[from + index] = Math.max(want[from + index], share);
      });
    } else if (need > least) {
      // The columns want enough as it is: each gives up less.
      const levels = fill(min.slice(from, to), want.slice(from, to), need);
      levels.forEach((value, index) => (min[from + index] = value));
    }
    // A cell that asks for no width wants all of its text on one line.
    const now = sum(want.slice(from, to));
    if (askedWidth(width, whole) === undefined && max > now && now > 0) {
      for (let at = from; at < to; at++) want[at] *= max / now;
    }
  }
  return { floor, min, want };
}

/** Adds the same to every column until they come to `total`, none past its `limit`. */
function fill(from: number[], limits: number[], total: number): number[] {
  const out = [...from];
  for (let round = 0; round < from.length; round++) {
    const open = out.flatMap((value, at) => (value < limits[at] - 1e-6 ? [at] : []));
    const left = total - sum(out);
    if (open.length === 0 || left < 1e-6) break;
    for (const at of open) out[at] = Math.min(limits[at], out[at] + left / open.length);
  }
  return out;
}

/** Shares `total` out among the columns. */
export function shareOut({ floor, min, want }: { floor: number[]; min: number[]; want: number[] }, total: number): number[] {
  const [least, wanted] = [sum(min), sum(want)];
  if (total >= wanted) return want.map((width) => (width * total) / (wanted || 1));
  if (total >= least) return min.map((width, at) => width + ((want[at] - width) * (total - least)) / (wanted - least));
  // Not even the least fits: words break, down to the cells' margins.
  const bare = sum(floor);
  if (least - bare < 1e-6 || total <= bare) return min.map((width) => (width * total) / (least || 1));
  return floor.map((width, at) => width + ((min[at] - width) * (total - bare)) / (least - bare));
}

/** The columns of a table that fits them to its content, in `room` points. */
export function fittedGrid(grid: number[], cells: CellWidth[], tableWidth: TableWidth | undefined, room: number): number[] {
  const asked = askedWidth(tableWidth, room);
  const current = sum(grid);
  const cramped = cells.some(({ from, to, min }) => to > from && min > sum(grid.slice(from, to)) + TOLERANCE);
  const settled = asked === undefined ? current <= room + TOLERANCE : Math.abs(current - asked) <= SETTLED;
  if (settled && !cramped) return grid;
  const needs = columnNeeds(grid, cells, asked ?? room);
  // A table may grow past the width it asks for, but then not past its room.
  const total = asked === undefined ? Math.min(sum(needs.want), room) : Math.max(asked, Math.min(sum(needs.min), room));
  return shareOut(needs, total);
}

/** The columns of a table of fixed widths: content does not count, the table's width does. */
export function fixedGrid(grid: number[], tableWidth: TableWidth | undefined, room: number): number[] {
  const current = sum(grid);
  const asked = askedWidth(tableWidth, room);
  if (asked === undefined || current <= 0 || Math.abs(current - asked) <= SETTLED) return grid;
  return grid.map((width) => (width * asked) / current);
}
