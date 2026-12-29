/** Gathers the letters of a page into the lines one reads, so that a line can be changed. */

import { apply, type Dot, inverse, type Matrix, times } from '../erase/shapes';
import { type PageGeometry, upright } from '../geometry';
import type { Letter } from '../letters';

/** Which edge of a line stays put when it gets longer or shorter. */
export type Hold = 'left' | 'center' | 'right' | 'both';

/** How some letters of a line look. */
export interface Style {
  font: string;
  /** From a font at a size of 1 to the page as shown, y downwards; without the place. */
  shape: [number, number, number, number];
  color: string;
  stroke: string | null;
  strokeWidth: number;
  alpha: number;
  mode: number;
  /** Between each two letters, in points. */
  spacing: number;
}

/** A letter, or a gap that reads as a space. Measured along the line, from its start. */
export interface Unit {
  text: string;
  x: number;
  /** Where the next one would stand. */
  end: number;
  width: number;
  /** Null for a gap. */
  code: number | null;
  char: string;
  style: number;
}

/** What letters a font of the document has, as far as they have been seen. */
export interface DocumentFont {
  /** For CSS. */
  family: string;
  weight: string;
  slant: string;
  /** Ours that comes closest, for letters it lacks. */
  file: string;
  letters: Map<string, { code: number; char: string; width: number }>;
}

export interface TextLine {
  id: string;
  /** On the page as shown. */
  start: Dot;
  /** The way it runs: a direction one long. */
  along: Dot;
  /** Of its largest letters, in points. */
  size: number;
  width: number;
  units: Unit[];
  styles: Style[];
  /** The instructions that draw it, by their place among those that show text. */
  ops: number[];
  /** Whether something that is not of it stands where one of those ended. */
  leads: boolean;
  /** For each style, a letter that is set in it, by its place in `letters`. */
  lead: number[];
  /** In the page's own coordinates. */
  letters: { x: number; y: number; code: number }[];
  hold: Hold;
  fonts: Record<string, DocumentFont>;
}

export const textOf = (line: TextLine) => line.units.map((unit) => unit.text).join('');

/** From the page's own coordinates to the page as shown, y downwards. */
export function toShown(geometry: PageGeometry): Matrix {
  return times(inverse(upright(geometry))!, [1, 0, 0, -1, 0, geometry.height]);
}

interface Seen {
  letter: Letter;
  shape: [number, number, number, number];
  at: Dot;
  to: Dot;
  along: Dot;
  size: number;
}

/** A line from right to left, or letters that a font only pretends to have. */
const UNREADABLE = /[\u0590-\u08ff\ue000-\uf8ff\ufb1d-\ufefc\ufffd\u0000-\u0008\u000e-\u001f]/;

export function linesOf(letters: Letter[], geometry: PageGeometry, fonts: Record<string, DocumentFont>): TextLine[] {
  const shown = toShown(geometry);
  const seen: Seen[] = [];
  // Several letters of one instruction go or stay together.
  const spoiled = new Set<number>();
  for (const letter of letters) {
    const [a, b, c, d, e, f] = times(letter.placed, shown);
    const size = Math.hypot(c, d);
    const length = Math.hypot(a, b);
    if (!letter.plain || letter.masked || letter.mode > 2 || (letter.mode !== 1 && !letter.color) || (letter.mode !== 0 && !letter.stroke) || !(size > 0.5) || !(length > 0.5) || !fonts[letter.fontId]) {
      spoiled.add(letter.op);
      continue;
    }
    if (e < 0 || f < 0 || e > geometry.width || f > geometry.height) {
      spoiled.add(letter.op);
      continue;
    }
    seen.push({ letter, shape: [a, b, c, d], at: [e, f], to: apply(shown, letter.end), along: [a / length, b / length], size });
  }

  // One instruction draws along one line, so whole ones are put together.
  const pieces = new Map<number, Seen[]>();
  for (const one of seen) {
    if (spoiled.has(one.letter.op)) continue;
    const piece = pieces.get(one.letter.op);
    if (piece) piece.push(one);
    else pieces.set(one.letter.op, [one]);
  }
  const place = (one: Seen, along: Dot) => one.at[0] * along[0] + one.at[1] * along[1];
  const across = (one: Seen, along: Dot) => one.at[1] * along[0] - one.at[0] * along[1];

  const rows: { along: Dot; base: number; size: number; parts: { from: number; to: number; letters: Seen[] }[] }[] = [];
  for (const piece of pieces.values()) {
    const [first] = piece;
    const { along, size } = first;
    const from = Math.min(...piece.map((one) => place(one, along)));
    const to = Math.max(...piece.map((one) => one.to[0] * along[0] + one.to[1] * along[1]));
    const base = across(first, along);
    let row = rows.find((one) => one.along[0] * along[0] + one.along[1] * along[1] > 0.9999 && Math.abs(one.base - base) < Math.max(one.size, size) * 0.08);
    if (!row) rows.push((row = { along, base, size, parts: [] }));
    row.parts.push({ from, to, letters: piece });
  }

  const lines: TextLine[] = [];
  for (const row of rows) {
    row.parts.sort((one, other) => one.from - other.from);
    let current: typeof row.parts = [];
    let end = -Infinity;
    const finish = () => {
      const line = current.length > 0 ? lineOf(current.flatMap((part) => part.letters), row.along, fonts) : null;
      if (line) lines.push(line);
      current = [];
    };
    for (const part of row.parts) {
      const size = Math.max(part.letters[0].size, current.at(-1)?.letters[0].size ?? 0);
      const blocked = part.from - end > size * 0.2 && rows.some((other) => other !== row && between(other, row, end, part.from));
      if (part.from - end > size * 0.6 || blocked) finish();
      current.push(part);
      end = Math.max(current.length > 1 ? end : -Infinity, part.to);
    }
    finish();
  }
  const followers = new Map(letters.flatMap(({ op, after }) => (after === null ? [] : [[after, op] as const])));
  for (const line of lines) {
    line.hold = holdOf(line, lines, geometry);
    line.leads = line.ops.some((op) => followers.has(op) && !line.ops.includes(followers.get(op)!));
  }
  return lines;
}

/** Whether another row, such as a raised number, has a letter in a gap of this one. */
function between(other: { along: Dot; base: number; size: number; parts: { from: number; to: number }[] }, row: { along: Dot; base: number; size: number }, from: number, to: number): boolean {
  if (other.along[0] * row.along[0] + other.along[1] * row.along[1] < 0.9999 || Math.abs(other.base - row.base) > row.size * 0.7) return false;
  return other.parts.some((part) => part.from < to && part.to > from && part.to - part.from < to - from + row.size * 0.5);
}

function lineOf(seen: Seen[], along: Dot, fonts: Record<string, DocumentFont>): TextLine | null {
  const x = (dot: Dot) => dot[0] * along[0] + dot[1] * along[1];
  seen.sort((one, other) => x(one.at) - x(other.at));
  const start = seen[0].at;
  const zero = x(start);

  const styles: Style[] = [];
  const lead: number[] = [];
  const units: Unit[] = [];
  for (const [index, { letter, shape, at, to }] of seen.entries()) {
    const { fontId, color, stroke, strokeWidth, alpha, mode, width } = letter;
    const wide = width * Math.hypot(shape[0], shape[1]);
    const from = x(at) - zero;
    const spacing = Math.max(0, x(to) - x(at) - wide);
    const look = { font: fontId, shape, color: color ?? '#000000', stroke, strokeWidth, alpha, mode };
    let style = styles.findIndex((one) => one.font === look.font && one.color === look.color && one.stroke === look.stroke && one.alpha === look.alpha && one.mode === look.mode && one.shape.every((value, part) => Math.abs(value - shape[part]) < 0.01));
    if (style < 0) {
      style = styles.push({ ...look, spacing: letter.text === ' ' ? 0 : spacing }) - 1;
      lead.push(index);
    }

    const before = units.at(-1);
    // Drawn twice, a little apart, to look bold.
    if (before && before.code === letter.code && from - before.x < wide * 0.25 && letter.text.trim()) continue;
    if (before && before.text !== ' ' && letter.text !== ' ' && from - before.end > Math.hypot(shape[2], shape[3]) * 0.17) {
      units.push({ text: ' ', x: before.end, end: from, width: from - before.end, code: null, char: '', style: before.style });
    }
    // Two letters in one shape are still two to whoever types.
    units.push({ text: letter.text.replace(/[\ufb00-\ufb06]/g, (joined) => joined.normalize('NFKC')), x: from, end: from + wide + spacing, width: wide, code: letter.code, char: letter.char, style });
  }
  // Word ends its paragraphs with a space, which is not for the reader to see.
  while (units.at(-1)?.text === ' ') units.pop();
  while (units[0]?.text === ' ') units.shift();
  if (units.length === 0) return null;
  const first = units[0].x;
  for (const unit of units) {
    unit.x -= first;
    unit.end -= first;
  }

  const text = units.map((unit) => unit.text).join('');
  if (UNREADABLE.test(text) || units.some((unit) => unit.text === '')) return null;
  const used = new Set(units.map((unit) => styles[unit.style].font));
  return {
    id: String(seen.reduce((least, one) => Math.min(least, one.letter.op), Infinity)),
    start: [start[0] + along[0] * first, start[1] + along[1] * first],
    along,
    size: Math.max(...units.map((unit) => Math.hypot(styles[unit.style].shape[2], styles[unit.style].shape[3]))),
    width: units[units.length - 1].x + units[units.length - 1].width,
    units,
    styles,
    lead,
    ops: [...new Set(seen.map((one) => one.letter.op))],
    leads: false,
    letters: seen.map(({ letter }) => ({ x: letter.placed[4], y: letter.placed[5], code: letter.code })),
    hold: 'left',
    fonts: Object.fromEntries([...used].map((id) => [id, fonts[id]])),
  };
}

/** The edge it shares with the lines around it is the one to keep. */
function holdOf(line: TextLine, lines: TextLine[], page: { width: number; height: number }): Hold {
  const [ux, uy] = line.along;
  const edge = (one: TextLine) => {
    const from = one.start[0] * ux + one.start[1] * uy;
    return { from, to: from + one.width, base: one.start[1] * ux - one.start[0] * uy };
  };
  const own = edge(line);
  let [left, right, center] = [false, false, false];
  let [least, most] = [own.from, own.to];
  for (const other of lines) {
    if (other === line || other.along[0] * ux + other.along[1] * uy < 0.9999) continue;
    const { from, to, base } = edge(other);
    [least, most] = [Math.min(least, from), Math.max(most, to)];
    const away = Math.abs(base - own.base);
    if (away < line.size * 0.5 || away > line.size * 4) continue;
    if (Math.abs(from - own.from) < 1) left = true;
    if (Math.abs(to - own.to) < 1) right = true;
    if (Math.abs(from + to - own.from - own.to) < 2) center = true;
  }
  const spaces = line.units.filter((unit) => unit.text === ' ').length;
  if (left && right) return spaces > 2 ? 'both' : /^[\d\s.,%()+-]+$/.test(textOf(line)) ? 'right' : 'left';
  // A heading, in the middle of the page or of all there is on it.
  const middle = (own.from + own.to) / 2;
  const inMiddle = [(least + most) / 2, (page.width * ux + page.height * uy) / 2].some((one) => Math.abs(middle - one) < 2);
  if (!left && !right && own.from - least > line.size && inMiddle) center = true;
  return right ? 'right' : center && !left ? 'center' : 'left';
}

/** Stretches of a line that say something. Dots and dashes to write on are left to be written on. */
export function spokenParts(line: TextLine): [number, number][] {
  const out: [number, number][] = [];
  let at = 0;
  for (const part of textOf(line).split(/((?:[._\u2026\u2013\u2014-]\s?){4,}|\u2026{2,})/)) {
    // A unit may be more than one character long.
    let length = 0;
    const from = at;
    while (length < part.length && at < line.units.length) length += line.units[at++].text.length;
    const own = line.units.slice(from, at);
    if (own.length > 0 && !/^[._\u2026\u2013\u2014\s-]*$/.test(part)) out.push([own[0].x, own[own.length - 1].x + own[own.length - 1].width]);
  }
  return out;
}
