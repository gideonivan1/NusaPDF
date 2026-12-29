/** Cutting rectangles out of outlines and lines. */

export type Matrix = [number, number, number, number, number, number];
export type Dot = [number, number];

/** Left, bottom, right, top. */
export interface Rect {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

export const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];

/** `first`, and then `second`. */
export function times(first: Matrix, second: Matrix): Matrix {
  const [a, b, c, d, e, f] = first;
  const [g, h, i, j, k, l] = second;
  return [a * g + b * i, a * h + b * j, c * g + d * i, c * h + d * j, e * g + f * i + k, e * h + f * j + l];
}

export const apply = ([a, b, c, d, e, f]: Matrix, [x, y]: Dot): Dot => [a * x + c * y + e, b * x + d * y + f];

export function inverse([a, b, c, d, e, f]: Matrix): Matrix | null {
  const det = a * d - b * c;
  if (!Number.isFinite(det) || Math.abs(det) < 1e-14) return null;
  return [d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det];
}

export const corners = (x0: number, y0: number, x1: number, y1: number, matrix: Matrix): Dot[] =>
  ([[x0, y0], [x1, y0], [x1, y1], [x0, y1]] as Dot[]).map((dot) => apply(matrix, dot));

export function bounds(dots: Dot[]): Rect {
  const out = { x0: Infinity, y0: Infinity, x1: -Infinity, y1: -Infinity };
  for (const [x, y] of dots) {
    out.x0 = Math.min(out.x0, x);
    out.y0 = Math.min(out.y0, y);
    out.x1 = Math.max(out.x1, x);
    out.y1 = Math.max(out.y1, y);
  }
  return out;
}

export const overlap = (a: Rect, b: Rect) => a.x0 < b.x1 && b.x0 < a.x1 && a.y0 < b.y1 && b.y0 < a.y1;
export const common = (a: Rect, b: Rect): Rect => ({ x0: Math.max(a.x0, b.x0), y0: Math.max(a.y0, b.y0), x1: Math.min(a.x1, b.x1), y1: Math.min(a.y1, b.y1) });
export const grown = ({ x0, y0, x1, y1 }: Rect, by: number): Rect => ({ x0: x0 - by, y0: y0 - by, x1: x1 + by, y1: y1 + by });

/** Whether a four-sided box, however it is turned, shares anything with a rectangle. */
export function quadMeets(quad: Dot[], rect: Rect): boolean {
  if (!overlap(bounds(quad), rect)) return false;
  const box = corners(rect.x0, rect.y0, rect.x1, rect.y1, IDENTITY);
  // A line between the two exists along one of the box's sides, or not at all.
  for (let i = 0; i < 4; i++) {
    const [from, to] = [quad[i], quad[(i + 1) % 4]];
    const [nx, ny] = [to[1] - from[1], from[0] - to[0]];
    if (nx === 0 && ny === 0) continue;
    const along = (dots: Dot[]) => dots.map(([x, y]) => x * nx + y * ny);
    const [a, b] = [along(quad), along(box)];
    if (Math.max(...a) <= Math.min(...b) || Math.max(...b) <= Math.min(...a)) return false;
  }
  return true;
}

/** The share of a segment within a rectangle, as two places along it. */
function within([x0, y0]: Dot, [x1, y1]: Dot, rect: Rect): [number, number] | null {
  let [from, to] = [0, 1];
  const [dx, dy] = [x1 - x0, y1 - y0];
  for (const [move, room] of [
    [-dx, x0 - rect.x0],
    [dx, rect.x1 - x0],
    [-dy, y0 - rect.y0],
    [dy, rect.y1 - y0],
  ]) {
    if (move === 0) {
      if (room <= 0) return null;
    } else if (move < 0) from = Math.max(from, room / move);
    else to = Math.min(to, room / move);
  }
  return from < to ? [from, to] : null;
}

/** Whether a line runs through a rectangle. A single point counts where it lies inside. */
export function lineMeets(line: Dot[], rect: Rect): boolean {
  if (line.length === 1) return line[0][0] > rect.x0 && line[0][0] < rect.x1 && line[0][1] > rect.y0 && line[0][1] < rect.y1;
  return line.some((dot, index) => index > 0 && within(line[index - 1], dot, rect) !== null);
}

/** What is left of a line outside a rectangle. */
export function lineWithout(line: Dot[], rect: Rect): Dot[][] {
  if (line.length === 1) return lineMeets(line, rect) ? [] : [line];
  const out: Dot[][] = [];
  let current: Dot[] = [line[0]];
  const finish = () => {
    if (current.length > 1) out.push(current);
  };
  for (let i = 1; i < line.length; i++) {
    const [from, to] = [line[i - 1], line[i]];
    const inside = within(from, to, rect);
    if (!inside) {
      current.push(to);
      continue;
    }
    const at = (share: number): Dot => [from[0] + (to[0] - from[0]) * share, from[1] + (to[1] - from[1]) * share];
    if (inside[0] > 0) current.push(at(inside[0]));
    finish();
    current = inside[1] < 1 ? [at(inside[1]), to] : [to];
  }
  finish();
  return out;
}

/** One side of a straight cut through a filled outline. */
function side(ring: Dot[], axis: 0 | 1, limit: number, below: boolean): Dot[] {
  const keeps = (dot: Dot) => (below ? dot[axis] <= limit : dot[axis] >= limit);
  const out: Dot[] = [];
  for (const [index, dot] of ring.entries()) {
    const before = ring[(index + ring.length - 1) % ring.length];
    if (keeps(dot) !== keeps(before)) {
      const share = (limit - before[axis]) / (dot[axis] - before[axis]);
      const crossing: Dot = [before[0] + (dot[0] - before[0]) * share, before[1] + (dot[1] - before[1]) * share];
      crossing[axis] = limit;
      out.push(crossing);
    }
    if (keeps(dot)) out.push(dot);
  }
  return out;
}

/**
 * A filled outline without a rectangle: what is left of it, right of it, and
 * above and below in between. Each part winds as the whole did, so holes stay
 * holes.
 */
export function ringWithout(ring: Dot[], { x0, y0, x1, y1 }: Rect): Dot[][] {
  const middle = side(side(ring, 0, x0, false), 0, x1, true);
  return [side(ring, 0, x0, true), side(ring, 0, x1, false), side(middle, 1, y0, true), side(middle, 1, y1, false)].filter((part) => part.length > 2 && Math.abs(area(part)) > 1e-6);
}

function area(ring: Dot[]): number {
  return ring.reduce((sum, [x, y], index) => {
    const [nx, ny] = ring[(index + 1) % ring.length];
    return sum + x * ny - nx * y;
  }, 0) / 2;
}

/** How often a set of outlines goes around a point, and how many times it is crossed. */
export function covers(rings: Dot[][], [x, y]: Dot, evenOdd: boolean): boolean {
  let [winding, crossings] = [0, 0];
  for (const ring of rings) {
    for (const [index, [bx, by]] of ring.entries()) {
      const [ax, ay] = ring[(index + ring.length - 1) % ring.length];
      if (ay > y === by > y || ax + ((y - ay) / (by - ay)) * (bx - ax) <= x) continue;
      crossings++;
      winding += by > ay ? 1 : -1;
    }
  }
  return evenOdd ? crossings % 2 === 1 : winding !== 0;
}

/** A curve as short straight pieces, without its first point. */
export function curve(from: Dot, a: Dot, b: Dot, to: Dot): Dot[] {
  const length = Math.hypot(a[0] - from[0], a[1] - from[1]) + Math.hypot(b[0] - a[0], b[1] - a[1]) + Math.hypot(to[0] - b[0], to[1] - b[1]);
  const steps = Math.min(400, Math.max(8, Math.ceil(length / 1.5)));
  return Array.from({ length: steps }, (_, index) => {
    const t = (index + 1) / steps;
    const u = 1 - t;
    const mix = (axis: 0 | 1) => u * u * u * from[axis] + 3 * u * u * t * a[axis] + 3 * u * t * t * b[axis] + t * t * t * to[axis];
    return [mix(0), mix(1)] as Dot;
  });
}

/**
 * From just above the baseline to about the height of an x. A cover that only
 * brushes the tails of the line above, or the tops of the line below, does not
 * take that line along.
 */
export const CORE = { bottom: 0.05, top: 0.45, side: 0.15 };

export function coreOf(width: number): [number, number, number, number] {
  return [width * CORE.side, CORE.bottom, Math.max(width * (1 - CORE.side), width * CORE.side + 0.02), CORE.top];
}
