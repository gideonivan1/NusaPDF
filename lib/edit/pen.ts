/** What new marks are drawn with, and how a tool makes one. */

import { type Align, type Box, boxBetween, type FontName, type Mark, type MarkKind, type Point, straight, type TextMark } from './marks';

export type EditTool = 'select' | Exclude<MarkKind, 'image' | 'retype'>;

export interface Pen {
  font: FontName;
  bold: boolean;
  italic: boolean;
  size: number;
  align: Align;
  /** Of text. */
  color: string;
  /** Of outlines, lines and strokes. */
  stroke: string;
  width: number;
  fill: string | null;
  marker: string;
  /** Over what is erased. */
  cover: string;
}

export const FIRST_PEN: Pen = {
  font: 'sans',
  bold: false,
  italic: false,
  size: 12,
  align: 'left',
  color: '#000000',
  stroke: '#1f4fbf',
  width: 2,
  fill: null,
  marker: '#ffe94d',
  cover: '#000000',
};

export function newText(id: string, page: number, at: Point, pen: Pen): TextMark {
  const { font, bold, italic, size, align, color } = pen;
  // The click lands on the middle of the first line.
  return { kind: 'text', id, page, x: at.x, y: at.y - size * 0.6, w: null, text: '', font, bold, italic, size, align, color };
}

/** What dragging a drawing tool from one point to another makes. */
export function drawn(tool: Exclude<EditTool, 'select' | 'text' | 'ink'>, id: string, page: number, from: Point, to: Point, pen: Pen, square = false): Mark {
  const { stroke, width } = pen;
  if (tool === 'line' || tool === 'arrow') return { kind: tool, id, page, from, to: square ? straight(from, to) : to, stroke, width };
  const box: Box = boxBetween(from, to, square);
  if (tool === 'highlight') return { kind: tool, id, page, ...box, color: pen.marker };
  if (tool === 'erase') return { kind: tool, id, page, ...box, color: pen.cover };
  return { kind: tool, id, page, ...box, stroke, width, fill: pen.fill };
}

/** One of an ordinary size, for a click where a drag was possible, and for the keyboard. */
export function ordinary(tool: Exclude<EditTool, 'select' | 'text' | 'ink'>, id: string, page: number, at: Point, pen: Pen): Mark {
  const [w, h] = tool === 'highlight' || tool === 'erase' ? [140, 16] : tool === 'line' || tool === 'arrow' ? [120, 0] : [120, 80];
  return drawn(tool, id, page, { x: at.x - w / 2, y: at.y - h / 2 }, { x: at.x + w / 2, y: at.y + h / 2 }, pen);
}
