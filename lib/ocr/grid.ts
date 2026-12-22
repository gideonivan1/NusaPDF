/**
 * Finds the skew and the ruled table grid of a scanned page.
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

/** Half-width of the band a rule may wander in; scanned rules are never straight. */
const BAND = 6;
/** Shorter dark runs are letters. */
const MIN_RUN = 40;
/** A rule has to cover at least this much of the page to belong to a table. */
const MIN_COVERAGE = 0.2;

/** Positions of the long rules in one direction, on a page already straightened. */
function findRules({ data, width, height }: GrayImage, vertical: boolean): number[] {
  const across = vertical ? width : height;
  const along = vertical ? height : width;
  const dark = (a: number, b: number) => data[vertical ? b * width + a : a * width + b] < 170;

  const isRule = new Uint8Array(across * along);
  const own = new Float64Array(across);
  for (let a = 0; a < across; a++) {
    let start = -1;
    let last = -9;
    for (let b = 0; b <= along; b++) {
      if (b < along && dark(a, b)) {
        if (b - last > 4) start = b;
        last = b;
      } else if (start >= 0 && (b === along || b - last > 4)) {
        if (last - start >= MIN_RUN) {
          isRule.fill(1, a * along + start, a * along + last + 1);
          own[a] += last - start + 1;
        }
        start = -1;
      }
    }
  }

  // Coverage counts each point along the rule once, however the rule drifts
  // from one pixel row to the next inside the band.
  const coverage = new Float64Array(across);
  for (let b = 0; b < along; b++) {
    let counted = -1;
    for (let a = 0; a < across; a++) {
      if (!isRule[a * along + b]) continue;
      const end = Math.min(across - 1, a + BAND);
      for (let k = Math.max(counted + 1, a - BAND); k <= end; k++) coverage[k]++;
      counted = end;
    }
  }

  const threshold = Math.max(along * MIN_COVERAGE, coverage.reduce((m, v) => Math.max(m, v), 0) * 0.5);
  const rules: number[] = [];
  for (let a = 0; a < across; a++) {
    if (coverage[a] <= threshold) continue;
    let weight = 0;
    let sum = 0;
    for (; a < across && coverage[a] > threshold; a++) {
      weight += own[a];
      sum += own[a] * a;
    }
    if (weight > 0) rules.push(sum / weight);
  }
  return rules;
}

/** Row and column rules, or null when the page has no ruled table. Merged cells are not handled. */
export function detectGrid(image: GrayImage): { rows: number[]; columns: number[] } | null {
  const rows = findRules(image, false);
  const columns = findRules(image, true);
  return rows.length >= 3 && columns.length >= 3 ? { rows, columns } : null;
}
