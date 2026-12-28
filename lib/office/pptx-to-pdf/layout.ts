/**
 * Lays resolved slides out as drawing operations: shape outlines from their
 * preset geometry, pictures, tables, and text set the way PowerPoint sets
 * it — word wrap inside the shape's insets, bullets hanging in the indent,
 * line spacing as a percentage of the line, and the body anchored top,
 * middle, or bottom.
 *
 * The output is the Word engine's page format, so docx-to-pdf/render.ts
 * draws it — fonts, pictures, and the look-alike stretching included.
 */

import type { Face } from '../docx-to-pdf/fonts';
import { mapSymbols } from '../docx-to-pdf/fonts';
import type { DrawOp, LaidOutPage, Layered } from '../docx-to-pdf/layout';
import { Emf } from '../emf';
import { lineEnds, outline, place, placeText, textRect, toSvg, type Turn, turnTo, uprightOnSide } from '../geometry';
import type { Box, Bullet, Deck, Fill, Paint, Run, ShapeElement, Slide, Stroke, TableElement, TextBody, TextParagraph } from './deck';

export type FaceFor = (font: string, bold: boolean, italic: boolean) => Face;

/* ==========================================================================
   PowerPoint's text constants — measured against its own PDF export
   ========================================================================== */

/**
 * A line at 100% spacing is 1.2 times its font size, whatever the font, and
 * splits into ascent and descent in the font's own proportion. Measured on
 * PowerPoint's PDF export: Gill Sans and Arial at 20pt both step 24pt, with
 * the baseline 19.2pt and 19.44pt below the line's top.
 */
const LINE_FACTOR = 1.2;

/**
 * Where the baseline sits in a line spaced above 100%, or spaced exactly:
 * three quarters of the way down. Measured at 120%, 150%, 200%, and exact
 * 16pt and 30pt. At 100% and below it sits where the font puts it, less
 * whatever the reduction took off the line.
 */
const LOOSE_BASELINE = 0.75;

/**
 * How far a word may run past the line before it wraps. Measured: a line
 * 0.044pt too long stayed whole, one 0.064pt too long wrapped.
 */
const WRAP_TOLERANCE = 0.05;

const f = (value: number) => value.toFixed(3);

/** A font's ascent and descent in a line at 100% spacing. */
function split(face: Face, size: number): [number, number] {
  const total = face.ascent + face.descent;
  const line = size * LINE_FACTOR;
  return [(line * face.ascent) / total, (line * face.descent) / total];
}

/**
 * A font size under autofit's shrink: PowerPoint shows whole points —
 * 18pt at 92.5% is drawn at 17pt, 28pt at 90% at 25pt.
 */
function scaled(size: number, scale: number): number {
  return scale === 1 ? size : Math.max(1, Math.round(size * scale));
}

/* ==========================================================================
   Page builder
   ========================================================================== */

class Canvas {
  readonly ops: Layered[] = [];
  private turn: Turn | undefined;

  push(op: DrawOp) {
    this.ops.push({ layer: 1, order: 0, op, turn: this.turn });
  }

  /** Draws in a plane of its own, turned and moved onto the slide. */
  turned(turn: Turn, draw: () => void) {
    this.turn = turn;
    draw();
    this.turn = undefined;
  }

  /** Draws what fills a box that may be flipped or turned; `draw` gets the box to fill. */
  inBox(box: Box, draw: (box: Box) => void) {
    if (box.rot % 360 === 0 && !box.flipH && !box.flipV) draw(box);
    else {
      const level = { ...box, x: -box.w / 2, y: -box.h / 2, rot: 0, flipH: false, flipV: false };
      this.turned(turnTo(box.x + box.w / 2, box.y + box.h / 2, box.rot, box.flipH, box.flipV), () => draw(level));
    }
  }

  fillPath(d: string, fill: Fill) {
    if (!fill || fill.kind !== 'solid' || fill.paint.alpha <= 0) return;
    this.push({ kind: 'path', d, fill: fill.paint.color, fillOpacity: fill.paint.alpha < 1 ? fill.paint.alpha : undefined });
  }

  strokePath(d: string, stroke: Stroke) {
    if (!d || stroke.paint.alpha <= 0 || stroke.width <= 0) return;
    this.push({
      kind: 'path',
      d,
      stroke: stroke.paint.color,
      strokeWidth: stroke.width,
      strokeOpacity: stroke.paint.alpha < 1 ? stroke.paint.alpha : undefined,
      dash: stroke.dash?.map((length) => length * stroke.width),
      cap: stroke.cap === 'round' ? 1 : stroke.cap === 'square' ? 2 : 0,
    });
  }

  image(image: string, x: number, y: number, w: number, h: number, crop?: { left: number; top: number; right: number; bottom: number }, alpha = 1) {
    this.push({ kind: 'image', x, y, w, h, image, crop, opacity: alpha < 1 ? alpha : undefined });
  }
}

/* ==========================================================================
   Text
   ========================================================================== */

interface Word {
  text: string;
  run: Run;
  face: Face;
  size: number;
  /** Kerned, at the size the text is drawn: what PowerPoint wraps lines by. */
  width: number;
  space: boolean;
  /** Continues the word before it (a word split across runs): no break between. */
  glue?: boolean;
  /** A no-break space: stretches like a space, measures like a letter. */
  noBreak?: boolean;
  /** An optional hyphen, drawn, this wide, only where the line breaks at it. */
  hyphen?: number;
  kerning?: boolean;
  tab?: boolean;
  br?: boolean;
}

interface LineOut {
  words: { word: Word; x: number }[];
  width: number;
  ascent: number;
  descent: number;
  /** Largest font size on the line: what percentage spacing scales. */
  size: number;
  last: boolean;
}

const ROMAN: [number, string][] = [
  [1000, 'm'],
  [900, 'cm'],
  [500, 'd'],
  [400, 'cd'],
  [100, 'c'],
  [90, 'xc'],
  [50, 'l'],
  [40, 'xl'],
  [10, 'x'],
  [9, 'ix'],
  [5, 'v'],
  [4, 'iv'],
  [1, 'i'],
];

function numberLabel(scheme: string, value: number): string {
  const roman = (n: number) => {
    let out = '';
    for (const [amount, letters] of ROMAN) {
      while (n >= amount) {
        out += letters;
        n -= amount;
      }
    }
    return out;
  };
  const alpha = (n: number) => {
    let out = '';
    while (n > 0) {
      out = String.fromCharCode(97 + ((n - 1) % 26)) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  };
  let body = String(value);
  if (scheme.startsWith('alphaLc')) body = alpha(value);
  else if (scheme.startsWith('alphaUc')) body = alpha(value).toUpperCase();
  else if (scheme.startsWith('romanLc')) body = roman(value);
  else if (scheme.startsWith('romanUc')) body = roman(value).toUpperCase();
  if (scheme.endsWith('ParenBoth')) return `(${body})`;
  if (scheme.endsWith('ParenR')) return `${body})`;
  if (scheme.endsWith('Period')) return `${body}.`;
  if (scheme.endsWith('Plain')) return body;
  return `${body}.`;
}

export class SlideTypesetter {
  private readonly faceFor: FaceFor;
  private readonly metafiles: (image: string) => Emf | null;

  constructor(faceFor: FaceFor, metafiles: (image: string) => Emf | null = () => null) {
    this.faceFor = faceFor;
    this.metafiles = metafiles;
  }

  private face(run: Run) {
    return this.faceFor(run.font, run.bold, run.italic);
  }

  /** A line's height and how far below its top the baseline sits. */
  private lineBox(spacing: TextParagraph['lineSpacing'], line: LineOut, reduction: number): { height: number; baseline: number } {
    if ('pts' in spacing) return { height: spacing.pts, baseline: spacing.pts * LOOSE_BASELINE };
    const natural = line.ascent + line.descent;
    const pct = Math.max(0.1, spacing.pct - reduction);
    const height = natural * pct;
    return { height, baseline: pct <= 1 ? line.ascent - (1 - pct) * natural : height * LOOSE_BASELINE };
  }

  private words(paragraph: TextParagraph, scale: number): Word[] {
    const out: Word[] = [];
    for (const run of paragraph.runs) {
      const face = this.face(run);
      const size = scaled(run.size, scale);
      if (run.br) {
        out.push({ text: '', run, face, size, width: 0, space: false, br: true });
        continue;
      }
      if (run.tab) {
        out.push({ text: '', run, face, size, width: 0, space: false, tab: true });
        continue;
      }
      const text = mapSymbols(run.text, run.font);
      // PowerPoint kerns text from the run's threshold size up (kern="1200").
      const kerning = run.kern > 0 && size >= run.kern;
      // Words split into spaces and words, and a word again after a hyphen,
      // where PowerPoint may also break the line.
      // A no-break space stretches like a space in a justified line, but it
      // belongs to the word before it: the line may not break there, and it
      // does not hang past the line's end. Measured: PowerPoint moved
      // "sektor." plus a trailing no-break space to the next line, where
      // "sektor." alone fitted.
      const parts = (text.match(/[ \u00a0]+|[^ \u00a0]+/g) ?? []).flatMap((part) => (/^[ \u00a0]/.test(part) ? [part] : part.split(/(?<=[-–—](?=[^ \u00a0]))|(?=\u00ad)|(?<=\u00ad)/)));
      parts.forEach((whole, index) => {
        const space = /^[ \u00a0]/.test(whole);
        const optional = whole === '\u00ad';
        // Drawn as plain hyphens, which not every font has them besides; but
        // PowerPoint breaks no line after U+2010 or U+2011. Measured.
        const part = optional ? '' : whole.replace(/[\u2010\u2011]/g, '-');
        let width = face.width(part, size, kerning);
        // Kerning reaches across spaces too (Gill Sans pairs " A", "T ").
        if (space && kerning) {
          const before = parts[index - 1];
          const after = parts[index + 1];
          if (before) width += face.kern(before[before.length - 1], ' ') * size;
          if (after) width += face.kern(' ', after[0]) * size;
        }
        const previous = out[out.length - 1];
        const afterHyphen = index > 0 && /[-–—]$/.test(parts[index - 1]);
        const noBreak = space && !part.includes(' ');
        const afterNoBreak = previous !== undefined && previous.noBreak === true;
        const glue =
          (noBreak && previous !== undefined && !previous.space) ||
          (!space && (afterNoBreak || (!afterHyphen && previous !== undefined && !previous.space && !previous.br && !previous.tab && (previous.text !== '' || previous.hyphen !== undefined))));
        out.push({ text: part, run, face, size, width, space, noBreak, glue, kerning, hyphen: optional ? face.width('-', size) : undefined });
      });
    }
    return out;
  }

  /** Lines of one paragraph, broken to `width` (Infinity: no wrapping). */
  private breakLines(paragraph: TextParagraph, words: Word[], width: number, firstStart: number, restStart: number): LineOut[] {
    const lines: LineOut[] = [];
    let current: LineOut | null = null;
    let x = 0;
    /** Where the word being built on the current line starts. */
    let wordStart = 0;
    const open = (first: boolean) => {
      current = { words: [], width: 0, ascent: 0, descent: 0, size: 0, last: false };
      lines.push(current);
      x = first ? firstStart : restStart;
      wordStart = 0;
    };
    open(true);
    const measure = (line: LineOut, word: Word) => {
      const [ascent, descent] = split(word.face, word.size);
      line.ascent = Math.max(line.ascent, ascent);
      line.descent = Math.max(line.descent, descent);
      line.size = Math.max(line.size, word.size);
    };

    for (let index = 0; index < words.length; index++) {
      const word = words[index];
      const line = current!;
      if (word.br) {
        measure(line, word);
        open(false);
        continue;
      }
      if (word.tab) {
        const next = (Math.floor(x / paragraph.defaultTab + 1e-6) + 1) * paragraph.defaultTab;
        line.words.push({ word: { ...word, width: next - x }, x });
        x = next;
        continue;
      }
      if ((!word.space || word.noBreak) && x + word.width > width + WRAP_TOLERANCE && line.words.some((entry) => !entry.word.space)) {
        // Wrap: trailing spaces stay on the line they end, and a word split
        // across runs goes over whole.
        const optional = word.glue ? line.words.findLastIndex((entry, at) => at >= wordStart && entry.word.hyphen !== undefined && entry.x + entry.word.hyphen <= width + WRAP_TOLERANCE) : -1;
        let carried: LineOut['words'] = [];
        if (optional > 0) {
          carried = line.words.splice(optional + 1);
          const entry = line.words[optional];
          entry.word = { ...entry.word, text: '-', width: entry.word.hyphen! };
        } else if (word.glue && wordStart > 0 && line.words.slice(0, wordStart).some((entry) => !entry.word.space)) carried = line.words.splice(wordStart);
        open(false);
        for (const entry of carried) {
          current!.words.push({ word: entry.word, x });
          measure(current!, entry.word);
          x += entry.word.width;
        }
      }
      const target = current!;
      if (word.space && target.words.length === 0 && lines.length > 1) continue;
      if (!word.space && x + word.width > width + WRAP_TOLERANCE && target.words.length === 0 && Number.isFinite(width)) {
        // A word wider than the whole line breaks by character.
        let piece = '';
        for (const character of word.text) {
          if (x + word.face.width(piece + character, word.size) > width && piece) break;
          piece += character;
        }
        const rest = word.text.slice(piece.length);
        const head = { ...word, text: piece, width: word.face.width(piece, word.size, word.kerning) };
        target.words.push({ word: head, x });
        measure(target, head);
        x += head.width;
        if (rest) {
          const width = word.face.width(rest, word.size, word.kerning);
          words.splice(index + 1, 0, { ...word, text: rest, width });
        }
        continue;
      }
      if (!word.space && !word.glue) wordStart = target.words.length;
      target.words.push({ word, x });
      measure(target, word);
      x += word.width;
    }

    for (const line of lines) {
      let end = 0;
      for (const { word, x: at } of line.words) if (!word.space) end = Math.max(end, at + word.width);
      line.width = end;
    }
    if (lines.length > 0) lines[lines.length - 1].last = true;
    return lines;
  }

  /**
   * Sets a text body into a box. Returns the height it takes (for tables,
   * which grow to fit their text); draws only when `canvas` is given.
   */
  text(body: TextBody, box: { x: number; y: number; w: number; h: number }, canvas?: Canvas): number {
    const scale = body.fontScale;
    const width = body.wrap ? box.w - body.insets.l - body.insets.r : Infinity;

    interface Set {
      paragraph: TextParagraph;
      lines: LineOut[];
      before: number;
      after: number;
      bullet?: { text: string; face: Face; size: number; paint: Paint; x: number };
    }
    const sets: Set[] = [];

    body.paragraphs.forEach((paragraph, index) => {
      const words = this.words(paragraph, scale);
      const firstRun = paragraph.runs.find((run) => !run.br && !run.tab && run.text) ?? paragraph.end;
      const firstSize = scaled(firstRun.size, scale);
      let bulletSet: Set['bullet'];
      let firstStart = paragraph.marL + paragraph.indent;
      if (paragraph.bullet.kind !== 'none') {
        const bullet = paragraph.bullet as Exclude<Bullet, { kind: 'none' }>;
        const font = bullet.font ?? firstRun.font;
        const size = bullet.sizePts !== undefined ? bullet.sizePts * scale : firstSize * (bullet.sizePct ?? 1);
        const text = bullet.kind === 'char' ? mapSymbols(bullet.char, font) : numberLabel(bullet.scheme, bullet.startAt);
        const face = this.faceFor(bullet.kind === 'char' ? font : firstRun.font, bullet.kind === 'number' ? firstRun.bold : false, false);
        const x = paragraph.marL + paragraph.indent;
        bulletSet = { text, face, size, paint: bullet.paint ?? firstRun.paint, x };
        // The text starts at the left margin, unless the bullet reaches past
        // it; then at the next tab stop after the bullet.
        const bulletEnd = x + face.width(text, size);
        firstStart = bulletEnd <= paragraph.marL + 0.01 ? paragraph.marL : Math.ceil(bulletEnd / paragraph.defaultTab) * paragraph.defaultTab;
      }
      const lines = this.breakLines(paragraph, words, width, firstStart, paragraph.marL);
      // An empty paragraph (or line) is as tall as its end mark.
      const endFace = this.face(paragraph.end);
      for (const line of lines) {
        if (line.ascent === 0 && line.descent === 0) {
          const size = scaled(paragraph.end.size, scale);
          [line.ascent, line.descent] = split(endFace, size);
          line.size = size;
        }
      }
      const size = lines[0]?.size ?? firstSize;
      const amount = (spacing: TextParagraph['spaceBefore']) => ('pts' in spacing ? spacing.pts : spacing.pct * size * LINE_FACTOR);
      sets.push({
        paragraph,
        lines,
        before: index === 0 ? 0 : amount(paragraph.spaceBefore),
        after: amount(paragraph.spaceAfter),
        bullet: bulletSet,
      });
    });

    // Heights: space before each paragraph (not the first), its lines, and
    // the space after between paragraphs (not after the last).
    let total = 0;
    sets.forEach((set, index) => {
      total += set.before;
      for (const line of set.lines) total += this.lineBox(set.paragraph.lineSpacing, line, body.lineReduction).height;
      if (index < sets.length - 1) total += set.after;
    });
    const contentHeight = total + body.insets.t + body.insets.b;
    if (!canvas) return contentHeight;

    const available = box.h - body.insets.t - body.insets.b;
    let y = box.y + body.insets.t;
    if (body.anchor === 'ctr') y += (available - total) / 2;
    else if (body.anchor === 'b') y += available - total;
    const left = box.x + body.insets.l;
    const right = box.x + box.w - body.insets.r;

    sets.forEach((set, index) => {
      y += set.before;
      set.lines.forEach((line, lineIndex) => {
        const { height, baseline } = this.lineBox(set.paragraph.lineSpacing, line, body.lineReduction);
        const drawBaseline = y + baseline;
        let shift = 0;
        let extra = 0;
        const lineRight = Number.isFinite(width) ? right : left + line.width;
        const room = lineRight - left - line.width;
        if (set.paragraph.align === 'ctr') shift = Number.isFinite(width) ? room / 2 : (box.w - body.insets.l - body.insets.r - line.width) / 2;
        else if (set.paragraph.align === 'r') shift = Number.isFinite(width) ? room : box.w - body.insets.l - body.insets.r - line.width;
        else if ((set.paragraph.align === 'just' && !line.last) || set.paragraph.align === 'dist') {
          const spaces = line.words.filter(({ word }, at) => word.space && at > 0 && at < line.words.length - 1).length;
          if (spaces > 0) extra = room / spaces;
        }

        if (lineIndex === 0 && set.bullet) {
          const bullet = set.bullet;
          canvas.push({ kind: 'text', x: left + bullet.x + shift, y: drawBaseline, text: bullet.text, face: bullet.face, size: bullet.size, color: bullet.paint.color });
        }

        let offset = 0;
        for (const [at, { word, x }] of line.words.entries()) {
          if (word.space) {
            if (at > 0 && at < line.words.length - 1) offset += extra;
            continue;
          }
          if (!word.text) continue;
          const wx = left + x + shift + offset;
          const rise = (word.run.baseline / 100) * word.size;
          if (word.run.paint.alpha > 0) {
            canvas.push({
              kind: 'text',
              x: wx,
              y: drawBaseline - rise,
              text: word.text,
              face: word.face,
              size: word.size,
              color: word.run.paint.color,
              opacity: word.run.paint.alpha < 1 ? word.run.paint.alpha : undefined,
              width: word.kerning ? word.width : undefined,
            });
          }
          if (word.run.underline || word.run.strike) {
            // Underline runs on through the spaces that follow, like PowerPoint.
            let endX = wx + word.width;
            for (let next = at + 1; next < line.words.length; next++) {
              const following = line.words[next];
              if (following.word.run !== word.run || !following.word.space || next === line.words.length - 1) break;
              endX += following.word.width + extra;
            }
            const thickness = Math.max(0.5, word.face.underlineThickness * word.size);
            if (word.run.underline) {
              const uy = drawBaseline + word.face.underlinePosition * word.size;
              canvas.push({ kind: 'line', x1: wx, y1: uy, x2: endX, y2: uy, color: word.run.paint.color, width: thickness });
            }
            if (word.run.strike) {
              const sy = drawBaseline - word.size * 0.3;
              canvas.push({ kind: 'line', x1: wx, y1: sy, x2: endX, y2: sy, color: word.run.paint.color, width: thickness });
            }
          }
        }
        y += height;
      });
      if (index < sets.length - 1) y += set.after;
    });
    return contentHeight;
  }

  /* ----------------------------------------------------------- elements */

  private shape(element: ShapeElement, canvas: Canvas) {
    const { box } = element;
    const map = place(box);
    for (const { segments, open } of outline(element.geometry, box.w, box.h)) {
      const d = toSvg(segments, map);
      if (!open && element.fill) {
        if (element.fill.kind === 'image') {
          const { image, crop, alpha } = element.fill;
          canvas.inBox(box, (at) => canvas.image(image, at.x, at.y, at.w, at.h, crop, alpha));
        }
        else canvas.fillPath(d, element.fill);
      }
      const { stroke } = element;
      if (stroke && open) {
        const ends = lineEnds(segments, stroke.width, stroke.head, stroke.tail);
        canvas.strokePath(toSvg(ends.line, map), stroke);
        for (const head of ends.fills) canvas.fillPath(toSvg(head, map), { kind: 'solid', paint: stroke.paint });
        for (const head of ends.strokes) canvas.strokePath(toSvg(head, map), { ...stroke, dash: undefined, cap: 'round' });
      } else if (stroke) canvas.strokePath(d, stroke);
    }
    if (element.text && element.text.paragraphs.some((paragraph) => paragraph.runs.some((run) => run.text.trim() || run.br))) {
      const { text } = element;
      const { insets, turn } = text;
      const [w, h] = uprightOnSide(box, turn) ? [box.h, box.w] : [box.w, box.h];
      let { l, r, ...rest } = textRect(element.geometry, w, h);
      // Upside down, the area for text flips along: seen from the text, left to right.
      if (box.flipH !== box.flipV && !turn.upright) [l, r] = [r, l];
      const at = placeText(box, turn, { l: l + insets.l, t: rest.t + insets.t, r: r + insets.r, b: rest.b + insets.b }, false);
      const around = (x: number, y: number) => ({ x: x - insets.l, y: y - insets.t, w: at.width + insets.l + insets.r, h: at.room + insets.t + insets.b });
      if (at.angle === 0) this.text(text, around(at.x, at.y), canvas);
      else canvas.turned(turnTo(at.x, at.y, at.angle), () => this.text(text, around(0, 0), canvas));
    }
  }

  private table(element: TableElement, canvas: Canvas) {
    const columns = element.columns;
    const starts = [element.x];
    for (const width of columns) starts.push(starts[starts.length - 1] + width);

    // Rows grow to fit their text.
    const heights = element.rows.map((row) => row.height);
    element.rows.forEach((row, rowIndex) => {
      let column = 0;
      for (const cell of row.cells) {
        const span = Math.max(1, cell.gridSpan);
        if (!cell.merged && cell.rowSpan <= 1) {
          const width = starts[Math.min(starts.length - 1, column + span)] - starts[column];
          heights[rowIndex] = Math.max(heights[rowIndex], this.text(cell.text, { x: 0, y: 0, w: width, h: 0 }));
        }
        column += span;
      }
    });
    // A cell spanning rows that needs more room than they give grows the
    // last of them.
    element.rows.forEach((row, rowIndex) => {
      let column = 0;
      for (const cell of row.cells) {
        const span = Math.max(1, cell.gridSpan);
        if (!cell.merged && cell.rowSpan > 1) {
          const width = starts[Math.min(starts.length - 1, column + span)] - starts[column];
          const last = Math.min(heights.length - 1, rowIndex + cell.rowSpan - 1);
          const available = heights.slice(rowIndex, last + 1).reduce((sum, height) => sum + height, 0);
          const needed = this.text(cell.text, { x: 0, y: 0, w: width, h: 0 });
          if (needed > available) heights[last] += needed - available;
        }
        column += span;
      }
    });
    const tops = [element.y];
    for (const height of heights) tops.push(tops[tops.length - 1] + height);

    const borders: { stroke: Stroke; x1: number; y1: number; x2: number; y2: number }[] = [];
    element.rows.forEach((row, rowIndex) => {
      let column = 0;
      for (const cell of row.cells) {
        const span = Math.max(1, cell.gridSpan);
        if (!cell.merged) {
          const x0 = starts[column];
          const x1 = starts[Math.min(starts.length - 1, column + span)];
          const y0 = tops[rowIndex];
          const y1 = tops[Math.min(tops.length - 1, rowIndex + Math.max(1, cell.rowSpan))];
          if (cell.fill?.kind === 'solid') canvas.fillPath(`M${f(x0)},${f(y0)} L${f(x1)},${f(y0)} L${f(x1)},${f(y1)} L${f(x0)},${f(y1)} Z`, cell.fill);
          this.text(cell.text, { x: x0, y: y0, w: x1 - x0, h: y1 - y0 }, canvas);
          if (cell.borders.t) borders.push({ stroke: cell.borders.t, x1: x0, y1: y0, x2: x1, y2: y0 });
          if (cell.borders.b) borders.push({ stroke: cell.borders.b, x1: x0, y1: y1, x2: x1, y2: y1 });
          if (cell.borders.l) borders.push({ stroke: cell.borders.l, x1: x0, y1: y0, x2: x0, y2: y1 });
          if (cell.borders.r) borders.push({ stroke: cell.borders.r, x1: x1, y1: y0, x2: x1, y2: y1 });
        }
        column += span;
      }
    });
    // Borders over every fill, so a neighbour's fill cannot hide them.
    for (const border of borders) canvas.strokePath(`M${f(border.x1)},${f(border.y1)} L${f(border.x2)},${f(border.y2)}`, border.stroke);
  }

  slide(slide: Slide, width: number, height: number): LaidOutPage {
    const canvas = new Canvas();
    const background = slide.background;
    if (background?.kind === 'solid') canvas.fillPath(`M0,0 L${f(width)},0 L${f(width)},${f(height)} L0,${f(height)} Z`, background);
    else if (background?.kind === 'image') canvas.image(background.image, 0, 0, width, height, background.crop, background.alpha);

    for (const element of slide.elements) {
      if (element.kind === 'shape') this.shape(element, canvas);
      else if (element.kind === 'picture') {
        const { box } = element;
        // A metafile (a table pasted from Excel, say) is replayed as vectors.
        const metafile = this.metafiles(element.image);
        canvas.inBox(box, (at) => {
          if (metafile) for (const op of metafile.draw(at, this.faceFor)) canvas.push(op);
          else canvas.image(element.image, at.x, at.y, at.w, at.h, element.crop, element.alpha);
        });
        if (element.stroke) canvas.strokePath(toSvg(outline(element.geometry, box.w, box.h)[0].segments, place(box)), element.stroke);
      } else this.table(element, canvas);
    }
    return { width, height, ops: canvas.ops };
  }
}

/** The deck's pictures that are EMF metafiles, parsed once. */
export function metafilesOf(deck: Deck): (image: string) => Emf | null {
  const cache = new Map<string, Emf | null>();
  return (image) => {
    if (!cache.has(image)) {
      const data = deck.images.get(image);
      cache.set(image, data && data.type === 'other' ? Emf.parse(data.data) : null);
    }
    return cache.get(image) ?? null;
  };
}

export function layoutDeck(deck: Deck, faceFor: FaceFor): LaidOutPage[] {
  const typesetter = new SlideTypesetter(faceFor, metafilesOf(deck));
  return deck.slides.map((slide) => typesetter.slide(slide, deck.width, deck.height));
}
