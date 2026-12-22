/**
 * Finds the skew and the ruled tables of a scanned page.
 *
 * Tesseract reads a ruled table badly in one go: rules bleed into the letters
 * and rows get mixed. Reading each cell on its own avoids that, which requires
 * knowing where the cells are. Works on plain greyscale arrays, so the same code
 * runs in a worker, on the page, and under Node.
 */

export interface GrayImage {
  data: Uint8Array;
  width: number;
  height: number;
}

export function toGray(rgba: Uint8ClampedArray, width: number, height: number): GrayImage {
  const data = new Uint8Array(width * height);
  for (let i = 0; i < data.length; i++) {
    data[i] = (rgba[i * 4] * 77 + rgba[i * 4 + 1] * 150 + rgba[i * 4 + 2] * 29) >> 8;
  }
  return { data, width, height };
}

const MAX_SKEW = 4;

/**
 * Clockwise tilt in degrees. At the right angle, text lines and rules pile up in
 * few rows, so the squared row sums peak there.
 */
export function detectSkew({ data, width, height }: GrayImage): number {
  // Columns are sampled but rows never are: skipping rows would put every pixel
  // in the same few bins at 0° and make 0° win regardless of the page.
  const points: number[] = [];
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x += 7) if (data[y * width + x] < 140) points.push(x, y);
  }

  const margin = Math.ceil(width * Math.tan((MAX_SKEW + 1) * (Math.PI / 180)));
  const score = (degrees: number) => {
    const slope = Math.tan(degrees * (Math.PI / 180));
    const rows = new Float64Array(height + margin * 2);
    for (let i = 0; i < points.length; i += 2) rows[Math.round(points[i + 1] - points[i] * slope) + margin]++;
    return rows.reduce((sum, count) => sum + count * count, 0);
  };

  let best = 0;
  let bestScore = score(0);
  const search = (from: number, to: number, step: number) => {
    for (let angle = from; angle <= to; angle += step) {
      const value = score(angle);
      if (value > bestScore) [best, bestScore] = [angle, value];
    }
  };
  search(-MAX_SKEW, MAX_SKEW, 0.2);
  search(best - 0.2, best + 0.2, 0.02);
  return best;
}

/** Shorter dark runs are letters. */
const MIN_RUN = 40;
/** A scanned rule wavers and breaks up; pieces this close belong together. */
const DRIFT = 3;
const GAP = 15;
/** Anything thicker is a shaded area or a picture. */
const MAX_THICKNESS = 24;
/** Shorter pieces are the stems of large letters. */
const MIN_RULE = 60;
/** How far apart two rules may be and still touch, or still be the same line. */
const REACH = 12;
/**
 * A cell boundary counts as drawn when a rule covers this much of it. Low,
 * because scanned rules break up while a merged cell has nothing there at all.
 */
const MIN_DRAWN = 0.25;

export interface Rule {
  /** Where it sits across its own direction: y of a horizontal rule. */
  position: number;
  from: number;
  to: number;
}

/** Items joined by `link` end up in the same group. */
function groups(count: number): { link: (a: number, b: number) => void; collect: () => number[][] } {
  const parent = Array.from({ length: count }, (_, i) => i);
  const root = (i: number) => {
    while (parent[i] !== i) i = parent[i] = parent[parent[i]];
    return i;
  };
  return {
    link: (a, b) => {
      parent[root(a)] = root(b);
    },
    collect: () => {
      const byRoot = new Map<number, number[]>();
      for (let i = 0; i < count; i++) {
        const key = root(i);
        const members = byRoot.get(key);
        if (members) members.push(i);
        else byRoot.set(key, [i]);
      }
      return [...byRoot.values()];
    },
  };
}

/** The long rules in one direction, on a page already straightened. */
function findRules({ data, width, height }: GrayImage, vertical: boolean): Rule[] {
  const across = vertical ? width : height;
  const along = vertical ? height : width;
  const dark = (a: number, b: number) => data[vertical ? b * width + a : a * width + b] < 170;

  // Runs come out ordered by `at`, then by `from`.
  const runs: { at: number; from: number; to: number }[] = [];
  for (let a = 0; a < across; a++) {
    let start = -1;
    let last = -9;
    for (let b = 0; b <= along; b++) {
      if (b < along && dark(a, b)) {
        if (b - last > 4) start = b;
        last = b;
      } else if (start >= 0 && (b === along || b - last > 4)) {
        if (last - start >= MIN_RUN) runs.push({ at: a, from: start, to: last + 1 });
        start = -1;
      }
    }
  }

  const { link, collect } = groups(runs.length);
  let first = 0;
  for (let i = 0; i < runs.length; i++) {
    while (runs[first].at < runs[i].at - DRIFT) first++;
    for (let k = first; k < i; k++) {
      if (runs[k].from <= runs[i].to + GAP && runs[k].to >= runs[i].from - GAP) link(k, i);
    }
  }

  return collect().flatMap((members) => {
    let [weight, sum, from, to, low, high] = [0, 0, Infinity, 0, Infinity, 0];
    for (const run of members.map((i) => runs[i])) {
      weight += run.to - run.from;
      sum += run.at * (run.to - run.from);
      from = Math.min(from, run.from);
      to = Math.max(to, run.to);
      low = Math.min(low, run.at);
      high = Math.max(high, run.at);
    }
    if (to - from < MIN_RULE || high - low > MAX_THICKNESS) return [];
    return [{ position: sum / weight, from, to }];
  });
}

/** Distinct positions among rules that continue one another on the same line. */
function linesOf(rules: Rule[]): number[] {
  const lines: { sum: number; weight: number; last: number }[] = [];
  for (const { position, from, to } of [...rules].sort((a, b) => a.position - b.position)) {
    const line = lines.at(-1);
    if (line && position - line.last <= REACH) {
      line.sum += position * (to - from);
      line.weight += to - from;
      line.last = position;
    } else {
      lines.push({ sum: position * (to - from), weight: to - from, last: position });
    }
  }
  return lines.map(({ sum, weight }) => sum / weight);
}

/** Is there a rule on this line for a fair part of the stretch `from`-`to`? */
function drawn(rules: Rule[], line: number, from: number, to: number): boolean {
  const covered = rules
    .filter((rule) => Math.abs(rule.position - line) <= REACH)
    .reduce((sum, rule) => sum + Math.max(0, Math.min(rule.to, to) - Math.max(rule.from, from)), 0);
  return covered >= (to - from) * MIN_DRAWN;
}

export interface Cell {
  /** Pixels: x0, y0, x1, y1, on the rules themselves. */
  box: [number, number, number, number];
  /** Position in the grid of the cell's top-left corner. */
  row: number;
  column: number;
}

export interface Grid {
  rows: number[];
  columns: number[];
  /** Row by row, left to right. A merged cell appears once. */
  cells: Cell[];
}

/**
 * The ruled tables on the page, top to bottom, and the horizontal rules that
 * belong to none: underlines and the lines under a letterhead. A table is a set
 * of rules that touch.
 */
export function detectTables(image: GrayImage): { tables: Grid[]; rules: Rule[] } {
  const horizontal = findRules(image, false);
  const vertical = findRules(image, true);

  const { link, collect } = groups(horizontal.length + vertical.length);
  const reaches = (rule: Rule, position: number) =>
    position >= rule.from - REACH && position <= rule.to + REACH;
  for (const [i, h] of horizontal.entries()) {
    for (const [k, v] of vertical.entries()) {
      if (reaches(h, v.position) && reaches(v, h.position)) link(i, horizontal.length + k);
    }
  }

  const rules: Rule[] = [];
  const tables = collect().flatMap((members): Grid[] => {
    const across = members.filter((i) => i < horizontal.length).map((i) => horizontal[i]);
    const down = members.filter((i) => i >= horizontal.length).map((i) => vertical[i - horizontal.length]);
    const rows = linesOf(across);
    const columns = linesOf(down);
    // Two lines each way is a frame around something, not a table.
    if (rows.length < 2 || columns.length < 3) {
      rules.push(...across);
      return [];
    }
    return [{ rows, columns, cells: cellsOf(rows, columns, across, down) }];
  });

  const inside = (a: Grid, b: Grid) =>
    a.columns[0] > b.columns[0] &&
    a.columns.at(-1)! < b.columns.at(-1)! &&
    a.rows[0] > b.rows[0] &&
    a.rows.at(-1)! < b.rows.at(-1)!;
  const outer = tables
    // A table within a cell is read as part of that cell, not a second time.
    .filter((table) => !tables.some((other) => other !== table && inside(table, other)))
    .sort((a, b) => a.rows[0] - b.rows[0]);
  return { tables: outer, rules };
}

function cellsOf(rows: number[], columns: number[], across: Rule[], down: Rule[]): Cell[] {
  const height = rows.length - 1;
  const width = columns.length - 1;
  const openRight = (r: number, c: number) =>
    c + 1 < width && !drawn(down, columns[c + 1], rows[r], rows[r + 1]);
  const openBelow = (r: number, c: number) =>
    r + 1 < height && !drawn(across, rows[r + 1], columns[c], columns[c + 1]);

  const taken = new Set<number>();
  const cells: Cell[] = [];
  for (let r = 0; r < height; r++) {
    for (let c = 0; c < width; c++) {
      if (taken.has(r * width + c)) continue;

      let right = c;
      while (openRight(r, right) && !taken.has(r * width + right + 1)) right++;
      // Grows down only as a full rectangle, so a stray gap in one rule cannot
      // swallow a neighbour.
      let bottom = r;
      const span = Array.from({ length: right - c + 1 }, (_, k) => c + k);
      while (
        span.every((k) => openBelow(bottom, k)) &&
        span.every((k) => k === right || openRight(bottom + 1, k))
      ) {
        bottom++;
      }

      for (let y = r; y <= bottom; y++) for (const x of span) taken.add(y * width + x);
      cells.push({ box: [columns[c], rows[r], columns[right + 1], rows[bottom + 1]], row: r, column: c });
    }
  }
  return cells;
}
