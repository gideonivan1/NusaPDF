/**
 * Underlines, strikes and highlighting, the way Word sets them. The lines sit where the font
 * asks, but an underline belongs to the whole underlined stretch: one line,
 * placed and as thick as the average of the text over it. Measured on Word's
 * PDF export.
 */

import type { Face } from './fonts';
import type { DrawOp, Layered } from './layout';
import type { RunProps } from './styles';

/** A stretch of one line set alike: a word, spaces, or a tab. */
export interface Span {
  props: RunProps;
  color: string;
  face: Face;
  /** The size the lines are made for. */
  size: number;
  rise: number;
  x: number;
  w: number;
  /** Spaces or a tab: skipped by an underline of words only. */
  blank: boolean;
}

/** Dashes and gaps, points: the same at every size. */
const DASHES: Record<string, number[]> = {
  dotted: [1.44, 1.44],
  dash: [3.96, 1.92],
  dashLong: [7.92, 3.96],
  dotDash: [3, 0.96, 0.96, 0.96],
  dotDotDash: [2.16, 0.72, 0.72, 0.72, 0.72, 0.72],
};

/** The thick kinds, and the thin ones whose dashes they share. */
const HEAVY: Record<string, string> = {
  thick: 'single',
  dottedHeavy: 'dotted',
  dashedHeavy: 'dash',
  dashLongHeavy: 'dashLong',
  dashDotHeavy: 'dotDash',
  dashDotDotHeavy: 'dotDotDash',
};

/** No line is thinner than this, points. */
const HAIRLINE = 0.24;
/** The two lines of a double underline keep at least this far apart, points. */
const DOUBLE_GAP = 0.96;
/** From one crest of a wave to the next, points. */
const WAVE = 2.4;

const underlined = ({ props }: Span) => Boolean(props.underline) && props.underline !== 'none';

/**
 * Whether an underline runs on from one stretch to the next. Raised text
 * shares the line of the text beside it; lowered text has a line of its own.
 */
const runsOn = (a: Span, b: Span) => a.props.underline === b.props.underline && ((a.rise >= 0 && b.rise >= 0) || a.rise === b.rise);

/** Draws the lines of one line of text; `null` stands for anything they do not cross. */
export function drawRules(spans: (Span | null)[], baseline: number, ops: Layered[]) {
  let group: Span[] = [];
  const flush = () => {
    if (group.length > 0) underline(group, baseline, ops);
    group = [];
  };
  for (const span of spans) {
    if (!span || !underlined(span) || (group.length > 0 && !runsOn(group[group.length - 1], span))) flush();
    if (span && underlined(span)) group.push(span);
  }
  flush();
  strikes(spans, baseline, ops);
}

/** Stretches side by side that `same` says are drawn alike, as one. */
function joined<T extends { x: number; w: number }>(parts: T[], same: (a: T, b: T) => boolean): T[] {
  const out: T[] = [];
  for (const part of parts) {
    const last = out[out.length - 1];
    if (last && same(last, part) && Math.abs(last.x + last.w - part.x) < 0.5) last.w = part.x + part.w - last.x;
    else out.push({ ...part });
  }
  return out;
}

/** Highlighting and shading behind text: one box over each stretch in a colour, spaces and tabs included. */
export function drawGrounds(parts: { x: number; w: number; color: string }[], top: number, height: number, ops: Layered[]) {
  for (const { x, w, color } of joined(parts, (a, b) => a.color === b.color)) {
    ops.push({ layer: 1, order: -1, op: { kind: 'rect', x, y: top, w, h: height, fill: color } });
  }
}

function underline(group: Span[], baseline: number, ops: Layered[]) {
  // The lowest text carries the line: a superscript in the stretch neither
  // moves it nor counts towards its thickness.
  const rise = Math.min(...group.map((span) => span.rise));
  const carrying = group.filter((span) => span.rise === rise);
  const total = carrying.reduce((sum, span) => sum + span.w, 0);
  if (total <= 0) return;
  const average = (value: (span: Span) => number) => carrying.reduce((sum, span) => sum + value(span) * span.w, 0) / total;
  const depth = average(({ face, size }) => face.rules.underline * size);
  const thick = Math.max(HAIRLINE, average(({ face, size }) => face.rules.underlineWidth * size));

  const foot = baseline - rise;
  const style = group[0].props.underline!;
  const colored = group.filter((span) => style !== 'words' || !span.blank).map((span) => ({ x: span.x, w: span.w, color: span.props.underlineColor ?? span.color }));
  for (const { x, w, color } of joined(colored, (a, b) => a.color === b.color)) {
    for (const op of strands(style, x, x + w, foot, depth, thick, color)) ops.push({ layer: 1, order: 0, op });
  }
}

/** An underline of a kind, for a single one that starts `depth` below the text's foot. */
function strands(style: string, x1: number, x2: number, foot: number, depth: number, thick: number, color: string): DrawOp[] {
  const line = (top: number, width: number, dash?: number[]): DrawOp => ({ kind: 'line', x1, x2, y1: foot + top + width / 2, y2: foot + top + width / 2, color, width, dash });
  const wave = (middle: number, height: number, width: number): DrawOp => ({ kind: 'path', d: ripple(x1, x2, foot + middle, height), stroke: color, strokeWidth: width });
  // Kinds that take more room start halfway up to the text.
  const high = depth / 2;
  const half = Math.max(HAIRLINE, thick / 2);
  const second = Math.max(depth + thick / 2, high + half + DOUBLE_GAP);

  switch (style) {
    case 'double':
      return [line(high, half), line(second, half)];
    case 'wave':
    case 'wavyHeavy': {
      const height = Math.max(0.6, thick);
      return [wave(high + (height + HAIRLINE) / 2, height, style === 'wave' ? HAIRLINE : 0.96)];
    }
    case 'wavyDouble': {
      const height = Math.max(0.12, thick / 2 - 0.12);
      const middle = high + (height + HAIRLINE) / 2;
      return [wave(middle, height, HAIRLINE), wave(middle + height + HAIRLINE, height, HAIRLINE)];
    }
    default:
      return HEAVY[style] ? [line(high, second - high, DASHES[HEAVY[style]])] : [line(depth, thick, DASHES[style])];
  }
}

/** A wave from one x to another, about a height. */
function ripple(from: number, to: number, middle: number, height: number): string {
  const step = WAVE / 2;
  const at = (x: number, y: number) => `${x.toFixed(3)},${y.toFixed(3)}`;
  let y = middle - height / 2;
  let d = `M${at(from, y)}`;
  for (let x = from; x < to - 0.01; x += step) {
    const next = 2 * middle - y;
    // The last ripple stops where the text does, even half-way.
    const part = Math.min(1, (to - x) / step);
    if (part < 1) d += ` L${at(to, y + (next - y) * part)}`;
    else d += ` C${at(x + step / 2, y)} ${at(x + step / 2, next)} ${at(x + step, next)}`;
    y = next;
  }
  return d;
}

/** Strikes keep to their own text: each size has its own. */
function strikes(spans: (Span | null)[], baseline: number, ops: Layered[]) {
  const parts = spans.flatMap((span) => {
    if (!span || !(span.props.strike || span.props.doubleStrike)) return [];
    const { face, size, props } = span;
    const width = Math.max(HAIRLINE, face.rules.strikeWidth * size);
    return [{ x: span.x, w: span.w, y: baseline - span.rise - face.rules.strike * size + width / 2, width, double: Boolean(props.doubleStrike), color: span.color }];
  });
  const alike = (a: (typeof parts)[number], b: (typeof parts)[number]) => a.color === b.color && a.double === b.double && Math.abs(a.y - b.y) < 0.01 && Math.abs(a.width - b.width) < 0.01;
  for (const { x, w, y, width, double, color } of joined(parts, alike)) {
    for (const at of double ? [y - width, y + width] : [y]) ops.push({ layer: 1, order: 0, op: { kind: 'line', x1: x, y1: at, x2: x + w, y2: at, color, width } });
  }
}
