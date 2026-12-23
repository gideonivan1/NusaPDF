/**
 * Paragraph borders and shading, the way Word sets them: a border takes room,
 * paragraphs with the same borders and edges share one box, and a box cut by
 * the end of a page stays open there. Measured on Word's PDF export.
 */

import type { Block, Paragraph } from './document';
import type { DrawOp, Layered } from './layout';
import type { BorderLine, ParaProps } from './styles';

/** How far borders and shading stand out from the text's edges, beyond the space asked for. */
const MARGIN = 1.45;

/** A border's parallel lines from the top down, or left to right: a line, a gap, a line, … */
function rule({ style, width: w }: BorderLine): number[] {
  const thin = 0.75;
  const reverse = style.startsWith('thickThin');
  const ordered = (parts: number[]) => (reverse ? parts.reverse() : parts);
  switch (style) {
    case 'double':
      return [w, w, w];
    case 'triple':
      return [w, w, w, w, w];
    case 'thinThickSmallGap':
    case 'thickThinSmallGap':
      return ordered([w, thin, thin]);
    case 'thinThickMediumGap':
    case 'thickThinMediumGap':
      return ordered([w, w / 2, w / 2]);
    case 'thinThickLargeGap':
    case 'thickThinLargeGap':
      return ordered([2 * thin, w, thin]);
    case 'thinThickThinSmallGap':
      return [thin, thin, w, thin, thin];
    case 'thinThickThinMediumGap':
      return [w / 2, w / 2, w, w / 2, w / 2];
    case 'thinThickThinLargeGap':
      return [thin, w, 2 * thin, w, thin];
    case 'threeDEmboss':
    case 'threeDEngrave':
      return [w + 2 * Math.max(thin, w / 2)];
    // Drawn straight, in the room the waves take.
    case 'wave': {
      const room = w > 1 && w < 3 ? 3.75 : 3;
      return [0, (room - thin) / 2, thin, (room - thin) / 2, 0];
    }
    case 'dashDotStroked':
      return [3];
    case 'doubleWave':
      return [0, 1.1, thin, 1.55, thin, 1.1, 0];
    default:
      return [w];
  }
}

export const thickness = (border: BorderLine) => rule(border).reduce((sum, part) => sum + part, 0);

/** Dash patterns, in widths of the line. */
const DASHES: Record<string, number[]> = {
  dotted: [1, 1],
  dashed: [3, 1],
  dashSmallGap: [4, 1],
  dotDash: [3, 1, 1, 1],
  dotDotDash: [3, 1, 1, 1, 1, 1],
};

/** A border's lines, each with its distance from the border's outer edge; the outermost first. */
function strands(border: BorderLine, outerFirst: boolean): { at: number; width: number }[] {
  const parts = outerFirst ? rule(border) : rule(border).reverse();
  const out: { at: number; width: number }[] = [];
  let at = 0;
  parts.forEach((width, index) => {
    if (index % 2 === 0 && width > 0) out.push({ at, width });
    at += width;
  });
  return out;
}

/** Border styles in the order of the specification, which numbers them from 1. */
const STYLES = [
  'single', 'thick', 'double', 'dotted', 'dashed', 'dotDash', 'dotDotDash', 'triple',
  'thinThickSmallGap', 'thickThinSmallGap', 'thinThickThinSmallGap', 'thinThickMediumGap', 'thickThinMediumGap', 'thinThickThinMediumGap',
  'thinThickLargeGap', 'thickThinLargeGap', 'thinThickThinLargeGap', 'wave', 'doubleWave', 'dashSmallGap', 'dashDotStroked',
  'threeDEmboss', 'threeDEngrave', 'outset', 'inset',
];
const BROKEN = ['dotted', 'dashed', 'dotDash', 'dotDotDash'];

/**
 * The border seen where two cells meet and each has its own: the one with
 * the greater width times the number of its style, then the higher number,
 * then the darker. Dots and dashes give way to any other line, however thin.
 * Measured in Word: it does not matter whether a cell, its table, or a style
 * gives the border.
 */
export function stronger(a: BorderLine | null, b: BorderLine | null): BorderLine | null {
  if (!a || !b) return a ?? b;
  const [first, second] = [a, b].map((border) => {
    const [red, green, blue] = [1, 3, 5].map((at) => parseInt(border.color.slice(at, at + 2), 16));
    const number = Math.max(1, STYLES.indexOf(border.style) + 1);
    return [BROKEN.includes(border.style) ? 0 : -number * border.width, -number, red + blue + 2 * green, blue + 2 * green, green];
  });
  const index = first.findIndex((value, at) => Math.abs(value - second[at]) > 0.01);
  return index >= 0 && second[index] < first[index] ? b : a;
}

/**
 * Draws a table border along x (`across` false) or y, its thickness starting
 * at `from`. `outerFirst` puts its outermost line there.
 */
export function drawBorder(border: BorderLine, across: boolean, from: number, start: number, end: number, outerFirst: boolean, ops: Layered[]) {
  for (const { at, width } of strands(border, outerFirst)) {
    const middle = from + at + width / 2;
    const [x1, y1, x2, y2] = across ? [middle, start, middle, end] : [start, middle, end, middle];
    ops.push({ layer: 1, order: 1, op: { kind: 'line', x1, y1, x2, y2, color: border.color, width, dash: DASHES[border.style]?.map((part) => part * width) } });
  }
}

/**
 * The colour of one side of an "outset" or "inset" border where every box
 * stands apart: light and dark sides. Cells are shaded the other way round
 * from the table around them.
 */
function raised(border: BorderLine, side: 'top' | 'bottom' | 'left' | 'right', ofCell: boolean): BorderLine {
  if (border.style !== 'outset' && border.style !== 'inset') return border;
  const light = (border.style === 'outset') === (side === 'top' || side === 'left') !== ofCell;
  if (border.auto) return { ...border, color: light ? '#F0F0F0' : '#A0A0A0' };
  const half = (at: number) => (parseInt(border.color.slice(at, at + 2), 16) >> 1).toString(16).padStart(2, '0');
  return light ? border : { ...border, color: `#${half(1)}${half(3)}${half(5)}`.toUpperCase() };
}

/**
 * Draws one side of a box standing apart: a cell of a table with cell
 * spacing, or that table itself. Its lines come in the same order on every
 * side. At a corner with another side, the inner ones stop short of it.
 */
export function drawSide(
  border: BorderLine | null | undefined,
  side: 'top' | 'bottom' | 'left' | 'right',
  ofCell: boolean,
  from: number,
  [start, end]: [number, number],
  corners: [boolean, boolean],
  ops: Layered[],
) {
  if (!border) return;
  const upright = side === 'left' || side === 'right';
  const { color } = raised(border, side, ofCell);
  for (const { at, width } of strands(border, true)) {
    const depth = side === 'top' || side === 'left' ? at : thickness(border) - at - width;
    const middle = from + at + width / 2;
    const [first, last] = [start + (corners[0] ? depth : 0), end - (corners[1] ? depth : 0)];
    const [x1, y1, x2, y2] = upright ? [middle, first, middle, last] : [first, middle, last, middle];
    ops.push({ layer: 1, order: 1, op: { kind: 'line', x1, y1, x2, y2, color, width, dash: DASHES[border.style]?.map((part) => part * width) } });
  }
}

/** The paragraph's own edges: a first line hanging out to the left belongs in the box. */
const edges = (props: ParaProps) => ({
  left: (props.indLeft ?? 0) + Math.min(0, props.firstLine ?? 0),
  right: props.indRight ?? 0,
});

const hasBorders = (props: ParaProps) => Object.values(props.borders ?? {}).some(Boolean);

/** Whether two paragraphs in a row stand in one box, or on one stretch of shading. */
function shareBox(upper: Block | undefined, lower: Block | undefined): boolean {
  if (upper?.kind !== 'paragraph' || lower?.kind !== 'paragraph' || lower.props.pageBreakBefore) return false;
  const [a, b] = [upper.props, lower.props];
  if (!hasBorders(a) && !(a.shading && b.shading)) return false;
  const [first, second] = [edges(a), edges(b)];
  if (Math.abs(first.left - second.left) > 0.05 || Math.abs(first.right - second.right) > 0.05) return false;
  return (['top', 'bottom', 'left', 'right', 'between'] as const).every((side) => {
    const [one, other] = [a.borders?.[side], b.borders?.[side]];
    if (!one || !other) return !one && !other;
    return one.style === other.style && one.width === other.width && one.space === other.space && one.color === other.color;
  });
}

interface Lane {
  y: number;
  left?: number;
  right?: number;
}

/**
 * The box around one paragraph, page by page: `open` it where the paragraph
 * starts, `close` it at the foot of each page the paragraph is on, and
 * `resume` it at the top of the next.
 */
export class ParagraphBox {
  /** Room the bottom border takes below the last line. */
  readonly foot: number;
  private readonly props: ParaProps;
  private readonly after: number;
  private readonly joinsAbove: boolean;
  private readonly joinsBelow: boolean;
  private readonly shadedBelow: boolean;
  /** Where the sides and the shading start on this page, and the text. */
  private start = 0;
  private opening?: { border: BorderLine; y: number; across: boolean };
  /** Lines beside a floating object: from `y` on, the free stretch ends short of the column's edges. */
  private lanes: Lane[] = [];

  constructor(paragraph: Paragraph, above: Block | undefined, below: Block | undefined, after: number) {
    this.props = paragraph.props;
    this.after = after;
    this.joinsAbove = shareBox(above, paragraph);
    this.joinsBelow = shareBox(paragraph, below);
    this.shadedBelow = this.joinsBelow && below?.kind === 'paragraph' && Boolean(below.props.shading);
    const bottom = this.joinsBelow ? undefined : this.props.borders?.bottom;
    this.foot = bottom ? bottom.space + thickness(bottom) : 0;
  }

  /** Starts the paragraph at `y`, `before` being the space above it; returns where its first line goes. */
  open(y: number, before: number, pageTop: boolean): number {
    const { top, between } = this.props.borders ?? {};
    this.start = y;
    this.opening = undefined;
    this.lanes = [];
    if (this.joinsAbove) {
      if (!between) return y + before;
      // The line between two paragraphs opens the box on a new page.
      const at = pageTop ? y : y + between.space;
      this.opening = { border: between, y: at, across: pageTop };
      return at + thickness(between) + between.space + before;
    }
    if (top) {
      this.start = y + before;
      this.opening = { border: top, y: y + before, across: true };
      return y + before + thickness(top) + top.space;
    }
    // Without a top border the sides run along the space above; shading does not.
    if (this.props.shading) this.start = y + before;
    return y + before;
  }

  /** Goes on at the top of another page. */
  resume(y: number) {
    this.start = y;
    this.opening = undefined;
    this.lanes = [];
  }

  /** Lines from `y` on keep clear of floating objects: where their stretch starts and ends, if short of the column. */
  lane(y: number, left?: number, right?: number) {
    const last = this.lanes[this.lanes.length - 1];
    if (!last || last.left !== left || last.right !== right) this.lanes.push({ y, left, right });
  }

  /** Draws the part on this page, its last line ending at `bottom`. `left` and `width` are the column's. */
  close(bottom: number, last: boolean, left: number, width: number, ops: Layered[]) {
    const { shading } = this.props;
    const borders = this.props.borders ?? {};
    const bordered = hasBorders(this.props);
    if (!shading && !bordered) return;

    const own = edges(this.props);
    const x0 = left + own.left - MARGIN;
    const x1 = left + width - own.right + MARGIN;
    const inner = { left: x0 - (borders.left?.space ?? 0), right: x1 + (borders.right?.space ?? 0) };
    const outer = { left: borders.left ? inner.left - thickness(borders.left) : x0, right: borders.right ? inner.right + thickness(borders.right) : x1 };

    const closing = last && !this.joinsBelow ? borders.bottom : undefined;
    let end = bottom;
    if (closing) end = bottom + this.foot;
    else if (last && (this.joinsBelow ? bordered || this.shadedBelow : !shading)) end = bottom + this.after;

    // An object the lines keep clear of cuts the box short, and leaves that side open.
    const lanes = this.lanes.length > 0 ? this.lanes : [{ y: this.start } as Lane];
    const trim = (lane: Lane, from: number, to: number): [number, number] => [
      lane.left === undefined ? from : Math.max(from, lane.left - MARGIN),
      lane.right === undefined ? to : Math.min(to, lane.right + MARGIN),
    ];
    const [firstLane, lastLane] = [lanes[0], lanes[lanes.length - 1]];

    if (shading) {
      const y = this.opening?.across ? this.opening.y + thickness(this.opening.border) : this.start;
      const to = closing ? bottom + closing.space : end;
      lanes.forEach((lane, index) => {
        const [from, until] = trim(lane, ...((borders.left && borders.right ? [inner.left, inner.right] : [x0, x1]) as [number, number]));
        const top = index === 0 ? y : lane.y;
        const foot = lanes[index + 1]?.y ?? to;
        ops.push({ layer: 1, order: -2, op: { kind: 'rect', x: from, y: top, w: until - from, h: foot - top, fill: shading } });
      });
    }

    const line = (border: BorderLine, thick: number, ax: number, ay: number, bx: number, by: number) => {
      const op: DrawOp = { kind: 'line', x1: ax, y1: ay, x2: bx, y2: by, color: border.color, width: thick, dash: DASHES[border.style]?.map((part) => part * thick) };
      ops.push({ layer: 1, order: 0, op });
    };
    /** Lines of two borders that meet at a corner nest, each going as far as its like. */
    const nested = (border: BorderLine | null | undefined, count: number, index: number, outerFirst: boolean) => {
      const others = border ? strands(border, outerFirst) : [];
      return others.length === count ? others[index].at : 0;
    };
    const across = (border: BorderLine, y: number, isTop: boolean) => {
      const lines = strands(border, isTop);
      const total = thickness(border);
      lines.forEach(({ at, width: thick }, index) => {
        const middle = isTop ? y + at + thick / 2 : y + total - at - thick / 2;
        const [from, to] = trim(isTop ? firstLane : lastLane, outer.left + nested(borders.left, lines.length, index, true), outer.right - nested(borders.right, lines.length, index, false));
        line(border, thick, from, middle, to, middle);
      });
    };
    const opening = this.opening;
    if (opening?.across) across(opening.border, opening.y, true);
    else if (opening) {
      for (const { at, width: thick } of strands(opening.border, true)) {
        const y = opening.y + at + thick / 2;
        const [from, to] = trim(firstLane, borders.left ? inner.left : x0, borders.right ? inner.right : x1);
        line(opening.border, thick, from, y, to, y);
      }
    }
    if (closing) across(closing, bottom + closing.space, false);

    for (const side of ['left', 'right'] as const) {
      const border = borders[side];
      if (!border) continue;
      const lines = strands(border, side === 'left');
      lines.forEach(({ at, width: thick }, index) => {
        const x = side === 'left' ? outer.left + at + thick / 2 : outer.right - at - thick / 2;
        const from = this.start + (opening?.across ? nested(opening.border, lines.length, index, true) : 0);
        const to = end - (closing ? nested(closing, lines.length, index, false) : 0);
        for (let k = 0; k < lanes.length; k++) {
          if (lanes[k][side] !== undefined) continue;
          const top = k === 0 ? from : lanes[k].y;
          while (k + 1 < lanes.length && lanes[k + 1][side] === undefined) k++;
          line(border, thick, x, top, x, lanes[k + 1]?.y ?? to);
        }
      });
    }
  }
}
