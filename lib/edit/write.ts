/** Draws what was added onto the pages of the PDF. Runs in the engine's worker. */

import {
  BlendMode,
  concatTransformationMatrix,
  decodePDFRawStream,
  LineCapStyle,
  LineJoinStyle,
  PDFArray,
  type PDFDocument,
  type PDFFont,
  type PDFImage,
  PDFName,
  type PDFPage,
  PDFRawStream,
  popGraphicsState,
  pushGraphicsState,
  rgb,
  setLineJoin,
} from 'pdf-lib';
import type { Ink } from './ink';

/** A page as pdf.js showed it, so that both agree on where its top left corner is. */
export interface PageGeometry {
  /** The visible part, in the page's own coordinates: left, bottom, right, top. */
  view: number[];
  rotate: number;
  userUnit: number;
  /** As shown: rotated, in points. */
  width: number;
  height: number;
}

export interface InkedPage {
  index: number;
  geometry: PageGeometry;
  ink: Ink[];
}

export interface EditAssets {
  fonts: Record<string, Uint8Array>;
  images: Record<string, { data: Uint8Array; type: 'jpg' | 'png' }>;
}

export async function drawInk(pdf: PDFDocument, pages: InkedPage[], assets: EditAssets, onProgress?: (done: number, total: number) => void): Promise<void> {
  const fonts = new Map<string, { font: PDFFont; known: Set<number> }>();
  const images = new Map<string, PDFImage>();

  // Embedded once, however many pages carry it.
  for (const { ink } of pages) {
    for (const item of ink) {
      if (item.op === 'text' && !fonts.has(item.font)) {
        if (fonts.size === 0) pdf.registerFontkit((await import('@pdf-lib/fontkit')).default as never);
        const font = await pdf.embedFont(assets.fonts[item.font], {
          // pdf-lib's subsetter loses the accented letters of Carlito.
          subset: !item.font.startsWith('Carlito'),
          // Lines were measured letter by letter.
          features: { liga: false, clig: false, calt: false, dlig: false, kern: false },
        });
        fonts.set(item.font, { font, known: new Set(font.getCharacterSet()) });
      }
      if (item.op === 'image' && !images.has(item.image)) {
        const { data, type } = assets.images[item.image];
        images.set(item.image, type === 'jpg' ? await pdf.embedJpg(data) : await pdf.embedPng(data));
      }
    }
  }

  for (const [done, { index, geometry, ink }] of pages.entries()) {
    const page = pdf.getPage(index);
    const { height } = geometry;

    // Two pages may share one list of contents: what is added goes to this one only.
    const contents = page.node.Contents();
    if (contents instanceof PDFArray) page.node.set(PDFName.of('Contents'), pdf.context.obj(contents.asArray()));

    // pdf-lib closes the state it opened around the page's own drawing. What
    // that drawing itself left open is closed here, or its scale would be ours.
    const left = statesLeftOpen(page);
    page.pushOperators(...Array.from({ length: left }, () => popGraphicsState()), pushGraphicsState(), concatTransformationMatrix(...upright(geometry)));
    for (const item of ink) {
      if (item.op === 'text') {
        const { font, known } = fonts.get(item.font)!;
        for (const { text, x, y } of item.lines) {
          const drawable = [...text].filter((letter) => known.has(letter.codePointAt(0)!)).join('');
          if (drawable.trim()) page.drawText(drawable, { x, y: height - y, size: item.size, font, color: colorOf(item.color) });
        }
      } else if (item.op === 'image') {
        page.drawImage(images.get(item.image)!, { x: item.x, y: height - item.y - item.h, width: item.w, height: item.h });
      } else {
        page.pushOperators(pushGraphicsState(), setLineJoin(item.round ? LineJoinStyle.Round : LineJoinStyle.Miter));
        page.drawSvgPath(item.d, {
          x: 0,
          y: height,
          color: item.fill ? colorOf(item.fill) : undefined,
          borderColor: item.stroke ? colorOf(item.stroke) : undefined,
          borderWidth: item.stroke ? item.width : undefined,
          borderLineCap: item.round ? LineCapStyle.Round : LineCapStyle.Butt,
          blendMode: item.multiply ? BlendMode.Multiply : undefined,
        });
        page.pushOperators(popGraphicsState());
      }
    }
    page.pushOperators(popGraphicsState());
    onProgress?.(done + 1, pages.length);
  }
}

/** How many graphics states a page's drawing saves and never restores: some scanners do. */
export function statesLeftOpen(page: PDFPage): number {
  const contents = page.node.Contents();
  const streams = contents instanceof PDFArray ? contents.asArray().map((ref) => page.doc.context.lookup(ref)) : [contents];
  let depth = 0;
  try {
    // One token may not span two streams, but an inline picture's end is
    // looked for in its own only.
    for (const stream of streams) {
      if (stream instanceof PDFRawStream) depth = depthAfter(decodePDFRawStream(stream).decode(), depth);
    }
  } catch {
    // A filter pdf-lib does not know. Nearly every page is balanced.
    return 0;
  }
  return depth;
}

function depthAfter(bytes: Uint8Array, depth: number): number {
  const blank = (code: number | undefined) => code === undefined || code === 32 || (code >= 9 && code <= 13) || code === 0;
  const delimiter = (code: number | undefined) => blank(code) || '()<>[]{}/%'.includes(String.fromCharCode(code!));
  for (let i = 0; i < bytes.length; i++) {
    const code = bytes[i];
    if (code === 37 /* % */) {
      while (i < bytes.length && bytes[i] !== 10 && bytes[i] !== 13) i++;
    } else if (code === 40 /* ( */) {
      for (let open = 1; open > 0 && ++i < bytes.length; ) {
        if (bytes[i] === 92 /* \\ */) i++;
        else if (bytes[i] === 40) open++;
        else if (bytes[i] === 41) open--;
      }
    } else if (!delimiter(code)) {
      const from = i;
      while (!delimiter(bytes[i + 1])) i++;
      const length = i - from + 1;
      if (length === 1 && code === 113 /* q */) depth++;
      else if (length === 1 && code === 81 /* Q */) depth = Math.max(0, depth - 1);
      else if (length === 2 && code === 73 && bytes[i] === 68 /* ID */) {
        // The bytes of an inline picture may say anything, up to its EI.
        i += 2;
        while (i < bytes.length && !(blank(bytes[i - 1]) && bytes[i] === 69 && bytes[i + 1] === 73 && delimiter(bytes[i + 2]))) i++;
        i++;
      }
    } else if (code === 47 /* a name */) {
      while (!delimiter(bytes[i + 1])) i++;
    }
  }
  return depth;
}

/** From the page as shown, y upwards from its bottom left corner, to the page's own coordinates. */
function upright({ view: [x0, y0, x1, y1], rotate, userUnit }: PageGeometry): [number, number, number, number, number, number] {
  const s = 1 / userUnit;
  switch (((rotate % 360) + 360) % 360) {
    case 90:
      return [0, s, -s, 0, x1, y0];
    case 180:
      return [-s, 0, 0, -s, x1, y1];
    case 270:
      return [0, -s, s, 0, x0, y1];
    default:
      return [s, 0, 0, s, x0, y0];
  }
}

function colorOf(hex: string) {
  const value = parseInt(hex.slice(1), 16);
  return rgb(((value >> 16) & 255) / 255, ((value >> 8) & 255) / 255, (value & 255) / 255);
}
