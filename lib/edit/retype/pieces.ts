/** What the engine is told to take off a page, and to set in its place. */

import { apply, type Dot, inverse, type Matrix, times } from '../erase/shapes';
import type { PageGeometry } from '../geometry';
import type { Metrics } from '../ink';
import type { RetypeMark } from '../marks';
import { compose, runsOf } from './compose';
import { toShown } from './lines';

export interface Piece {
  /** From a font at a size of 1 to the page's own coordinates. */
  matrix: Matrix;
  /** A letter that is taken off, by its place in the list, whose font and colour it has. */
  letter: number;
  /** One of ours, in place of that font. */
  file: string | null;
  /** Numbers of letters, text, and in between how far to move, in thousandths, backwards. */
  items: ({ code: number } | { text: string } | number)[];
  color: string;
  stroke: string | null;
  strokeWidth: number;
  alpha: number;
  mode: number;
}

export interface RetypedPage {
  index: number;
  /** In the page's own coordinates. */
  take: { x: number; y: number; code: number }[];
  pieces: Piece[];
}

/** A letter another reader should find in the result, in the page's own coordinates. */
export interface Expected {
  text: string;
  x: number;
  y: number;
}

export function retypedPage(index: number, marks: RetypeMark[], geometry: PageGeometry, metricsOf: (file: string) => Metrics): { page: RetypedPage; expected: Expected[] } {
  const expected: Expected[] = [];
  const take: RetypedPage['take'] = [];
  const pieces: Piece[] = [];
  const back = inverse(toShown(geometry))!;
  for (const mark of marks) {
    const { line } = mark;
    const { glyphs } = compose(line, mark.text, mark.hold, metricsOf);
    const first = take.length;
    const place = (x: number): Dot => [line.start[0] + mark.x + line.along[0] * x, line.start[1] + mark.y + line.along[1] * x];
    const onPage = (at: number) => {
      const [x, y] = apply(back, place(at));
      return { x, y };
    };
    take.push(...line.letters);
    for (const run of runsOf(glyphs)) {
      const style = line.styles[run[0].style];
      const [a, b, c, d] = style.shape;
      const across = Math.hypot(a, b);
      const [{ file }] = run;
      const items: Piece['items'] = [];
      let from: number | null = null;
      let pen = 0;
      for (const { text, code, x, advance } of run) {
        // A gap that was never a letter stays a gap.
        if (!file && code === null) continue;
        from ??= pen = x;
        const move = ((pen - x) / across) * 1000;
        if (Math.abs(move) > 0.5) items.push(move);
        items.push(file ? { text } : { code: code! });
        pen = x + advance;
        if (text.trim()) expected.push({ text, ...onPage(x) });
      }
      if (from === null) continue;
      const at = place(from);
      const { color, stroke, strokeWidth, alpha, mode } = style;
      pieces.push({ matrix: times([a, b, c, d, at[0], at[1]], back), letter: first + line.lead[run[0].style], file, items, color, stroke, strokeWidth, alpha, mode });
    }
  }
  return { page: { index, take, pieces }, expected };
}
