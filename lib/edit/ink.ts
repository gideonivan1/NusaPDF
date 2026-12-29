/**
 * Turns marks into the few things there are to draw: text on its baselines,
 * outlines, and pictures. The screen and the PDF both draw from this, which
 * is what makes the saved page look like the edited one.
 */

import { around, type Box, type FontName, type Mark, type Point, type TextMark } from './marks';

export type Ink =
  | { op: 'text'; font: string; size: number; color: string; lines: TextLine[] }
  | { op: 'path'; d: string; stroke?: string; width?: number; fill?: string; round?: boolean; multiply?: boolean }
  | { op: 'image'; image: string; x: number; y: number; w: number; h: number };

export interface TextLine extends Point {
  text: string;
}

/** Of a font at a size of 1. */
export interface Metrics {
  ascent: number;
  descent: number;
  width: (text: string) => number;
}

export type MetricsOf = (file: string) => Metrics;

const FILES: Record<FontName, string> = {
  sans: 'LiberationSans',
  serif: 'LiberationSerif',
  mono: 'LiberationMono',
  carlito: 'Carlito',
};

export function fontFile({ font, bold, italic }: Pick<TextMark, 'font' | 'bold' | 'italic'>): string {
  return `${FILES[font]}-${bold ? (italic ? 'BoldItalic' : 'Bold') : italic ? 'Italic' : 'Regular'}.ttf`;
}

export const LINE_HEIGHT = 1.2;

/** The characters a line is drawn with: accents joined to their letters, no controls. */
const clean = (text: string) => text.normalize('NFC').replace(/\t/g, '    ').replace(/[\u0000-\u0008\u000b-\u001f\u007f\u00ad\u200b-\u200d\ufe00-\ufe0f\ufeff]/g, '');

export interface TextLayout extends Box {
  lines: TextLine[];
}

export function layoutText(mark: TextMark, metrics: Metrics): TextLayout {
  const { size } = mark;
  const wide = (text: string) => metrics.width(text) * size;
  const lines = clean(mark.text.replace(/\r\n?/g, '\n'))
    .split('\n')
    .flatMap((line) => (mark.w === null ? [line] : wrap(line, mark.w, wide)))
    .map((text) => ({ text, width: wide(text) }));
  const w = mark.w ?? Math.max(size * 0.5, ...lines.map((line) => line.width));
  const base = (LINE_HEIGHT - metrics.ascent - metrics.descent) / 2 + metrics.ascent;
  const share = mark.align === 'left' ? 0 : mark.align === 'center' ? 0.5 : 1;
  return {
    x: mark.x,
    y: mark.y,
    w,
    h: lines.length * LINE_HEIGHT * size,
    lines: lines.map(({ text, width }, index) => ({ text, x: mark.x + (w - width) * share, y: mark.y + (index * LINE_HEIGHT + base) * size })),
  };
}

/** Breaks a line at spaces, and inside a word only where it is longer than a line. */
function wrap(line: string, limit: number, wide: (text: string) => number): string[] {
  const out: string[] = [];
  let current = '';
  // The spaces before a word belong to it, until the line breaks there.
  for (const piece of line.match(/\s*\S+|\s+$/g) ?? []) {
    if (wide(current + piece) <= limit + 0.01) {
      current += piece;
      continue;
    }
    // Spaces that do not fit at the end of a line do not start another.
    if (piece.trim() === '') continue;
    let rest = piece;
    if (current !== '') {
      out.push(current);
      rest = piece.trimStart();
    }
    current = '';
    for (const letter of rest) {
      if (current !== '' && wide(current + letter) > limit + 0.01) {
        out.push(current);
        current = '';
      }
      current += letter;
    }
  }
  return [...out, current];
}

/** The box around a mark: what is outlined when it is selected. */
export function boxOf(mark: Mark, metricsOf: MetricsOf): Box {
  switch (mark.kind) {
    case 'text': {
      const { x, y, w, h } = layoutText(mark, metricsOf(fontFile(mark)));
      return { x, y, w, h };
    }
    case 'line':
    case 'arrow':
      return around([mark.from, mark.to]);
    case 'ink':
      return around(mark.points);
    default:
      return { x: mark.x, y: mark.y, w: mark.w, h: mark.h };
  }
}

export function toInk(mark: Mark, metricsOf: MetricsOf): Ink[] {
  switch (mark.kind) {
    case 'text': {
      const font = fontFile(mark);
      const lines = layoutText(mark, metricsOf(font)).lines.filter((line) => line.text.trim() !== '');
      return [{ op: 'text', font, size: mark.size, color: mark.color, lines }];
    }
    case 'image':
      return [{ op: 'image', image: mark.image, x: mark.x, y: mark.y, w: mark.w, h: mark.h }];
    case 'rect':
    case 'ellipse':
      return [{ op: 'path', d: mark.kind === 'rect' ? rectangle(mark) : ellipse(mark), fill: mark.fill ?? undefined, ...(mark.stroke ? { stroke: mark.stroke, width: mark.width } : {}) }];
    case 'erase':
      return [{ op: 'path', d: rectangle(mark), fill: mark.color }];
    case 'highlight':
      return [{ op: 'path', d: rectangle(mark), fill: mark.color, multiply: true }];
    case 'line':
      return [{ op: 'path', d: `M${at(mark.from)} L${at(mark.to)}`, stroke: mark.stroke, width: mark.width, round: true }];
    case 'arrow':
      return arrow(mark.from, mark.to, mark.stroke, mark.width);
    case 'ink':
      return [{ op: 'path', d: stroke(mark.points), stroke: mark.stroke, width: mark.width, round: true }];
  }
}

const n = (value: number) => String(Math.round(value * 100) / 100);
const at = ({ x, y }: Point) => `${n(x)} ${n(y)}`;

const rectangle = ({ x, y, w, h }: Box) => `M${n(x)} ${n(y)} L${n(x + w)} ${n(y)} L${n(x + w)} ${n(y + h)} L${n(x)} ${n(y + h)} Z`;

function ellipse({ x, y, w, h }: Box): string {
  const [cx, cy, rx, ry] = [x + w / 2, y + h / 2, w / 2, h / 2];
  // The handle length that makes four curves a circle.
  const [kx, ky] = [rx * 0.5523, ry * 0.5523];
  const curve = (...values: number[]) => `C${values.map(n).join(' ')}`;
  return [
    `M${n(cx + rx)} ${n(cy)}`,
    curve(cx + rx, cy + ky, cx + kx, cy + ry, cx, cy + ry),
    curve(cx - kx, cy + ry, cx - rx, cy + ky, cx - rx, cy),
    curve(cx - rx, cy - ky, cx - kx, cy - ry, cx, cy - ry),
    curve(cx + kx, cy - ry, cx + rx, cy - ky, cx + rx, cy),
    'Z',
  ].join(' ');
}

function arrow(from: Point, to: Point, color: string, width: number): Ink[] {
  const length = Math.hypot(to.x - from.x, to.y - from.y);
  if (length < 0.01) return [];
  const [ux, uy] = [(to.x - from.x) / length, (to.y - from.y) / length];
  const head = Math.min(length, 6 + width * 3);
  const half = head * 0.42;
  const neck = { x: to.x - ux * head, y: to.y - uy * head };
  const side = (sign: number) => ({ x: neck.x - uy * half * sign, y: neck.y + ux * half * sign });
  // The shaft ends inside the head, whose tip would otherwise be blunted by it.
  return [
    { op: 'path', d: `M${at(from)} L${at({ x: to.x - ux * head * 0.8, y: to.y - uy * head * 0.8 })}`, stroke: color, width, round: false },
    { op: 'path', d: `M${at(to)} L${at(side(1))} L${at(side(-1))} Z`, fill: color },
  ];
}

/** A freehand stroke, curved through the middle between each two points. */
function stroke(points: Point[]): string {
  const [first] = points;
  // A dot is a line that goes nowhere: its round ends make it one.
  if (points.length === 1) return `M${at(first)} L${n(first.x + 0.01)} ${n(first.y)}`;
  const middle = (a: Point, b: Point) => ({ x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 });
  const curves = points.slice(1, -1).map((point, index) => `Q${at(point)} ${at(middle(point, points[index + 2]))}`);
  return [`M${at(first)}`, `L${at(middle(first, points[1]))}`, ...curves, `L${at(points[points.length - 1])}`].join(' ');
}
