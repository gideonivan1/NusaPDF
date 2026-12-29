/**
 * What Edit PDF adds to a page, and the changes made to it.
 *
 * Every measure is in points of the page as it is shown: from its top left
 * corner, y downwards, with the page's own rotation already applied. Nothing
 * here knows about the screen or about PDF, so it runs in tests as it is.
 */

import type { Hold, TextLine } from './retype/lines';

export type FontName = 'sans' | 'serif' | 'mono' | 'carlito';
export type Align = 'left' | 'center' | 'right';

export interface Point {
  x: number;
  y: number;
}

export interface Box extends Point {
  w: number;
  h: number;
}

interface Placed {
  id: string;
  /** 0-indexed. */
  page: number;
}

export interface TextMark extends Placed, Point {
  kind: 'text';
  /** Where lines break. Without it they are as long as they were typed. */
  w: number | null;
  text: string;
  font: FontName;
  bold: boolean;
  italic: boolean;
  size: number;
  align: Align;
  color: string;
}

export interface ImageMark extends Placed, Box {
  kind: 'image';
  image: string;
}

export interface ShapeMark extends Placed, Box {
  kind: 'rect' | 'ellipse';
  stroke: string | null;
  fill: string | null;
  width: number;
}

export interface HighlightMark extends Placed, Box {
  kind: 'highlight';
  color: string;
}

/** Takes what is under it out of the file, and covers the place. */
export interface EraseMark extends Placed, Box {
  kind: 'erase';
  color: string;
}

/** Other words for a line that is in the PDF already. `x` and `y` are how far it was moved. */
export interface RetypeMark extends Placed, Point {
  kind: 'retype';
  line: TextLine;
  text: string;
  hold: Hold;
}

export interface LineMark extends Placed {
  kind: 'line' | 'arrow';
  from: Point;
  to: Point;
  stroke: string;
  width: number;
}

export interface InkMark extends Placed {
  kind: 'ink';
  points: Point[];
  stroke: string;
  width: number;
}

export type Mark = TextMark | ImageMark | ShapeMark | HighlightMark | EraseMark | RetypeMark | LineMark | InkMark;
export type MarkKind = Mark['kind'];
export type Handle = 'nw' | 'ne' | 'sw' | 'se' | 'e' | 'from' | 'to';

/** No side of a mark gets shorter than this. */
const LEAST = 6;
/** How much of a mark always stays on its page, so it can be taken hold of again. */
const HOLD = 12;

export function around(points: Point[]): Box {
  const xs = points.map((point) => point.x);
  const ys = points.map((point) => point.y);
  // Spread into Math.min would overflow the stack on a very long stroke.
  const least = (values: number[]) => values.reduce((a, b) => Math.min(a, b), Infinity);
  const most = (values: number[]) => values.reduce((a, b) => Math.max(a, b), -Infinity);
  const [x, y] = [least(xs), least(ys)];
  return { x, y, w: most(xs) - x, h: most(ys) - y };
}

/** The box a drag from one corner to another makes; `square` keeps its sides equal. */
export function boxBetween(from: Point, to: Point, square = false): Box {
  let [w, h] = [Math.abs(to.x - from.x), Math.abs(to.y - from.y)];
  if (square) w = h = Math.max(w, h);
  return { x: to.x < from.x ? from.x - w : from.x, y: to.y < from.y ? from.y - h : from.y, w, h };
}

export function moveMark(mark: Mark, dx: number, dy: number): Mark {
  const by = ({ x, y }: Point) => ({ x: x + dx, y: y + dy });
  if ('from' in mark) return { ...mark, from: by(mark.from), to: by(mark.to) };
  if ('points' in mark) return { ...mark, points: mark.points.map(by) };
  return { ...mark, ...by(mark) };
}

/** Moves a mark no further than leaves some of it on the page. */
export function keepOnPage(mark: Mark, box: Box, page: { width: number; height: number }): Mark {
  const shift = (at: number, size: number, limit: number) => {
    const hold = Math.min(HOLD, size);
    return Math.min(limit - hold, Math.max(hold - size, at)) - at;
  };
  const [dx, dy] = [shift(box.x, box.w, page.width), shift(box.y, box.h, page.height)];
  return dx === 0 && dy === 0 ? mark : moveMark(mark, dx, dy);
}

/** Pulls a corner of a box by some distance, the corner across from it staying put. */
function pull(box: Box, handle: Handle, dx: number, dy: number, ratio?: number): Box {
  const west = handle === 'nw' || handle === 'sw';
  const north = handle === 'nw' || handle === 'ne';
  let w = Math.max(LEAST, box.w + (west ? -dx : dx));
  let h = Math.max(LEAST, box.h + (north ? -dy : dy));
  if (ratio) {
    // Whichever way the pointer went furthest decides.
    if (w / ratio > h) h = w / ratio;
    else w = h * ratio;
  }
  return { x: west ? box.x + box.w - w : box.x, y: north ? box.y + box.h - h : box.y, w, h };
}

/** `box` is the mark's own, as text only knows its size once it is laid out. */
export function resizeMark(mark: Mark, box: Box, handle: Handle, dx: number, dy: number, square = false): Mark {
  switch (mark.kind) {
    case 'text':
      return handle === 'e' ? { ...mark, w: Math.max(mark.size, box.w + dx) } : mark;
    case 'line':
    case 'arrow': {
      if (handle !== 'from' && handle !== 'to') return mark;
      const end = { x: mark[handle].x + dx, y: mark[handle].y + dy };
      return { ...mark, [handle]: square ? straight(mark[handle === 'from' ? 'to' : 'from'], end) : end };
    }
    case 'retype':
      return mark;
    case 'image':
      return { ...mark, ...pull(mark, handle, dx, dy, mark.w / mark.h) };
    case 'ink': {
      const next = pull({ ...box, w: Math.max(box.w, 0.01), h: Math.max(box.h, 0.01) }, handle, dx, dy);
      const scale = (value: number, from: number, size: number, to: number, wide: number) => to + (size > 0.01 ? ((value - from) / size) * wide : wide / 2);
      return { ...mark, points: mark.points.map(({ x, y }) => ({ x: scale(x, box.x, box.w, next.x, next.w), y: scale(y, box.y, box.h, next.y, next.h) })) };
    }
    default:
      return { ...mark, ...pull(mark, handle, dx, dy, square ? 1 : undefined) };
  }
}

/** The end of a line held to the nearest eighth of a turn. */
export function straight(from: Point, to: Point): Point {
  const length = Math.hypot(to.x - from.x, to.y - from.y);
  const step = Math.PI / 4;
  const angle = Math.round(Math.atan2(to.y - from.y, to.x - from.x) / step) * step;
  return { x: from.x + Math.cos(angle) * length, y: from.y + Math.sin(angle) * length };
}

/**
 * What was erased lies below everything added, so nothing added can end up
 * under a cover, where it would still be in the file. Changed lines are the
 * page's own, and are erased like the rest of it.
 */
export function stacked(marks: Mark[]): Mark[] {
  const level = (mark: Mark) => (mark.kind === 'retype' ? 0 : mark.kind === 'erase' ? 1 : 2);
  return [...marks].sort((one, other) => level(one) - level(other));
}

/** Whether there is anything of it to see in the PDF. */
export function isVisible(mark: Mark): boolean {
  if (mark.kind === 'text') return mark.text.trim() !== '';
  if (mark.kind === 'retype') return mark.x !== 0 || mark.y !== 0 || mark.text !== mark.line.units.map((unit) => unit.text).join('');
  if (mark.kind === 'rect' || mark.kind === 'ellipse') return mark.stroke !== null || mark.fill !== null;
  return true;
}

/* ==========================================================================
   Changes, with undo and redo
   ========================================================================== */

export interface Edits {
  /** The document they belong to: another one starts afresh. */
  file: string | null;
  marks: Mark[];
  past: Mark[][];
  future: Mark[][];
  /** Names the change under way. More of the same is one step to undo. */
  tag: string | null;
}

export type EditAction =
  | { type: 'change'; file: string; change: (marks: Mark[]) => Mark[]; tag?: string }
  /** Text left empty: if it was only just added, as though it never was. */
  | { type: 'discard'; file: string; id: string }
  | { type: 'undo' }
  | { type: 'redo' };

export const NO_EDITS: Edits = { file: null, marks: [], past: [], future: [], tag: null };
const HISTORY = 100;

export function editReducer(state: Edits, action: EditAction): Edits {
  switch (action.type) {
    case 'change': {
      const current = state.file === action.file ? state : { ...NO_EDITS, file: action.file };
      const marks = action.change(current.marks);
      if (marks === current.marks) return current;
      if (action.tag && action.tag === current.tag) return { ...current, marks, future: [] };
      return { ...current, marks, past: [...current.past, current.marks].slice(-HISTORY), future: [], tag: action.tag ?? null };
    }
    case 'discard': {
      if (state.file !== action.file) return state;
      const before = state.past.at(-1);
      if (before && state.tag === textTag(action.id) && !before.some((mark) => mark.id === action.id)) {
        return { ...state, marks: before, past: state.past.slice(0, -1), tag: null };
      }
      return editReducer(state, { type: 'change', file: action.file, tag: textTag(action.id), change: (marks) => marks.filter((mark) => mark.id !== action.id) });
    }
    case 'undo': {
      const marks = state.past.at(-1);
      return marks ? { ...state, marks, past: state.past.slice(0, -1), future: [state.marks, ...state.future], tag: null } : state;
    }
    case 'redo': {
      const [marks, ...future] = state.future;
      return marks ? { ...state, marks, past: [...state.past, state.marks], future, tag: null } : state;
    }
  }
}

/** Adding a text and typing it are one step. */
export const textTag = (id: string) => `teks:${id}`;
