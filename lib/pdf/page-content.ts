/**
 * Reads the drawable primitives of one PDF page — positioned text runs with
 * their real font style and colour, vector shapes, and image placements.
 *
 * This is the raw material for PDF to Word. `getTextContent()` alone gives
 * strings and positions but not whether a run is bold, what colour it is, or
 * anything about the ruled lines that make a table a table and the pictures
 * that make a report a report. Those only exist in the operator list, so this
 * walks it with the same state machine the canvas renderer uses (save/restore,
 * transform, clip) and records geometry instead of painting.
 *
 * Isomorphic on purpose: it only needs a pdf.js page and the OPS table, so the
 * same code runs in the browser for users and in Node for the verification
 * scripts. Every coordinate returned is in PDF points, top-down (y grows
 * downward, origin at the top-left of the visible page), which is the frame
 * Word thinks in.
 */

import type { PDFPageProxy } from 'pdfjs-dist';

export interface Rect {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

export interface FontStyle {
  /** Family as Word knows it: "Arial", "Calibri Light", "Times New Roman". */
  family: string;
  bold: boolean;
  italic: boolean;
}

/** Where a link leads: an address, or how far down which page. Equal keys mean the same place. */
export interface Link {
  key: string;
  url?: string;
  page?: number;
  y?: number;
}

export interface TextRun {
  text: string;
  x0: number;
  x1: number;
  baseline: number;
  /** Glyph box, from the font's ascent/descent. */
  top: number;
  bottom: number;
  size: number;
  font: FontStyle;
  /** `#rrggbb`. */
  color: string;
  /** Read by OCR, and possibly wrong. */
  uncertain?: boolean;
  /** Written as an index of the text before it. */
  script?: 'sub' | 'super';
  /** Where on the page the formula is that this stands for. */
  formula?: Rect;
  /** Which of its letters are links, in order. */
  links?: { start: number; end: number; link: Link }[];
}

export interface Shape {
  rect: Rect;
  /** Filled or stroked. A shape that is both is reported twice. */
  paint: 'fill' | 'stroke';
  color: string;
  lineWidth: number;
  /**
   * True when every segment of the path is horizontal or vertical — which is
   * what ruled table borders and cell shading always are, and what curves,
   * arrows, and diagonals never are.
   */
  axisAligned: boolean;
}

export interface ImagePlacement {
  rect: Rect;
  nativeWidth: number;
  nativeHeight: number;
}

export interface PageContent {
  pageNumber: number;
  width: number;
  height: number;
  runs: TextRun[];
  shapes: Shape[];
  images: ImagePlacement[];
  /**
   * Ink on a scan that is not text. Kept apart from `images` because it lies
   * behind the text rather than in line with it: a stamp overlaps a name.
   * `source` is where it is on the page, `rect` where it goes in Word.
   */
  pictures?: { rect: Rect; source: Rect }[];
  /** Text running up, down or upside down, which cannot be typed in line with the rest. */
  sideways?: Rect[];
  /** The page's rotation all of this is measured in, when it was read digitally. */
  rotation?: number;
  /** Areas that are links. */
  links?: { rects: Rect[]; link: Link }[];
}

type Matrix = [number, number, number, number, number, number];

const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];

function multiply(m: Matrix, n: Matrix): Matrix {
  // Result = n applied first, then m — the PDF `cm` convention (CTM' = n × CTM).
  return [
    n[0] * m[0] + n[1] * m[2],
    n[0] * m[1] + n[1] * m[3],
    n[2] * m[0] + n[3] * m[2],
    n[2] * m[1] + n[3] * m[3],
    n[4] * m[0] + n[5] * m[2] + m[4],
    n[4] * m[1] + n[5] * m[3] + m[5],
  ];
}

function apply(m: Matrix, x: number, y: number): [number, number] {
  return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
}

function boxOf(m: Matrix, x0: number, y0: number, x1: number, y1: number): Rect {
  const points = [apply(m, x0, y0), apply(m, x1, y0), apply(m, x1, y1), apply(m, x0, y1)];
  const xs = points.map((p) => p[0]);
  const ys = points.map((p) => p[1]);
  return { x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) };
}

export function intersect(a: Rect, b: Rect): Rect | null {
  const r = {
    x0: Math.max(a.x0, b.x0),
    y0: Math.max(a.y0, b.y0),
    x1: Math.min(a.x1, b.x1),
    y1: Math.min(a.y1, b.y1),
  };
  return r.x1 > r.x0 && r.y1 > r.y0 ? r : null;
}

/**
 * Some PDFs map glyphs to control characters. XML does not allow them, and a
 * single one makes Word, Excel and PowerPoint refuse the whole file.
 */
export function withoutControls(text: string): string {
  return text.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '');
}

/* ------------------------------------------------------------------ fonts */

const STYLE_TOKENS = /^(bold|italic|oblique|bolditalic|boldoblique|regular|roman|book|normal|mt|ps|psmt)$/i;

/**
 * "BCDEEE+Arial-BoldMT" -> Arial, bold. "ABCDEF+Calibri-Light" -> "Calibri
 * Light". "TimesNewRomanPS-BoldItalicMT" -> "Times New Roman", bold italic.
 *
 * Word resolves fonts by family name, so the subset prefix and the PostScript
 * style suffix have to go; weight words it does *not* model as bold/italic
 * (Light, Semibold, Narrow) stay part of the family, because in Word
 * "Calibri Light" and "Arial Narrow" are families of their own.
 */
export function parseFontName(raw: string | undefined): FontStyle {
  const name = (raw ?? '').replace(/^[A-Z]{6}\+/, '');
  if (!name) return { family: 'Arial', bold: false, italic: false };

  const [base, ...styleParts] = name.split(/[-,]/);
  const style = styleParts.join('');

  const bold = /bold|black|heavy/i.test(style) || /bold/i.test(base);
  const italic = /italic|oblique/i.test(style) || /italic/i.test(base);

  // Style words Word expresses as family names are kept.
  const extra = styleParts
    .flatMap((part) => part.replace(/(MT|PSMT|PS)$/, '').split(/(?=[A-Z])/))
    .filter((token) => token && !STYLE_TOKENS.test(token) && !/^(bold|italic|oblique)/i.test(token));

  let family = base
    .replace(/(PSMT|PS|MT)$/, '')
    .replace(/(Bold|Italic|Oblique)+$/i, '')
    // CamelCase -> spaced words, but keep runs like "MS" intact.
    .replace(/([a-z])([A-Z])/g, '$1 $2');

  if (extra.length > 0) family += ` ${extra.join(' ')}`;

  return { family: family.trim() || 'Arial', bold, italic };
}

/* ------------------------------------------------------------------- read */

interface GraphicsState {
  ctm: Matrix;
  clip: Rect | null;
  fill: string;
  stroke: string;
  lineWidth: number;
}

interface TextPaint {
  x: number;
  y: number;
  color: string;
  invisible: boolean;
  /** What it writes, without spaces. */
  letters: string;
}

/** Only the OPS entries this walker reacts to. */
export type OpsTable = Record<string, number>;

/** Fewer letters than this say nothing about which way a page is read. */
const MIN_LETTERS = 20;

/**
 * The rotation in which most of the page's text stands upright. Usually the
 * page's own, but a wide table is often printed sideways on an upright sheet.
 */
export async function uprightRotation(page: PDFPageProxy): Promise<number> {
  const view = page.getViewport({ scale: 1 }).transform as Matrix;
  const letters = [0, 0, 0, 0];
  for (const item of (await page.getTextContent()).items) {
    if (!('str' in item)) continue;
    const [across, down] = multiply(view, item.transform as Matrix);
    const quarters = Math.atan2(down, across) / (Math.PI / 2);
    // Slanted text, a watermark as a rule, belongs to no side.
    if (Math.abs(quarters - Math.round(quarters)) < 0.02) letters[(Math.round(quarters) + 4) % 4] += item.str.trim().length;
  }
  const most = letters.indexOf(Math.max(...letters));
  return letters[most] >= MIN_LETTERS ? (page.rotate - most * 90 + 360) % 360 : page.rotate;
}

export async function readPageContent(
  page: PDFPageProxy,
  OPS: OpsTable,
  rotation: number = page.rotate,
): Promise<PageContent> {
  const viewport = page.getViewport({ scale: 1, rotation });
  // Maps PDF user space onto the top-down visible page, rotation included.
  const view = viewport.transform as Matrix;

  const operatorList = await page.getOperatorList();

  const shapes: Shape[] = [];
  const images: ImagePlacement[] = [];
  const paints: TextPaint[] = [];

  let state: GraphicsState = {
    ctm: view,
    clip: null,
    fill: '#000000',
    stroke: '#000000',
    lineWidth: 1,
  };
  const stack: GraphicsState[] = [];
  let pendingClip = false;

  let textMatrix: Matrix = IDENTITY;
  let lineMatrix: Matrix = IDENTITY;
  let leading = 0;
  let renderMode = 0;

  const clipped = (rect: Rect): Rect | null => (state.clip ? intersect(rect, state.clip) : rect);

  const { fnArray, argsArray } = operatorList;

  for (let index = 0; index < fnArray.length; index++) {
    const fn = fnArray[index];
    const args = argsArray[index] as unknown[] | null;

    switch (fn) {
      case OPS.save:
        stack.push({ ...state });
        break;

      case OPS.restore:
        state = stack.pop() ?? state;
        break;

      case OPS.transform:
        state.ctm = multiply(state.ctm, args as unknown as Matrix);
        break;

      case OPS.paintFormXObjectBegin: {
        stack.push({ ...state });
        const [matrix, bbox] = args as [Matrix | null, number[] | null];
        if (matrix) state.ctm = multiply(state.ctm, matrix);
        if (bbox) {
          const box = boxOf(state.ctm, bbox[0], bbox[1], bbox[2], bbox[3]);
          state.clip = state.clip ? intersect(state.clip, box) : box;
        }
        break;
      }

      case OPS.paintFormXObjectEnd:
        state = stack.pop() ?? state;
        break;

      case OPS.clip:
      case OPS.eoClip:
        pendingClip = true;
        break;

      case OPS.setFillRGBColor:
        state.fill = String((args as string[])[0]);
        break;

      case OPS.setStrokeRGBColor:
        state.stroke = String((args as string[])[0]);
        break;

      case OPS.setLineWidth:
        state.lineWidth = Number((args as number[])[0]);
        break;

      case OPS.constructPath: {
        const [paintOp, data, minMax] = args as [number, unknown[], ArrayLike<number> | null];
        if (!minMax) break;

        const box = boxOf(state.ctm, minMax[0], minMax[1], minMax[2], minMax[3]);

        if (pendingClip) {
          // The path that immediately follows a clip operator *is* the clip.
          state.clip = state.clip ? intersect(state.clip, box) ?? { ...box, x1: box.x0, y1: box.y0 } : box;
          pendingClip = false;
        }

        if (paintOp === OPS.endPath) break;

        const axisAligned = isAxisAligned(data[0], state.ctm);
        const scale = Math.hypot(state.ctm[0], state.ctm[1]) || 1;

        const strokes =
          paintOp === OPS.stroke ||
          paintOp === OPS.closeStroke ||
          paintOp === OPS.fillStroke ||
          paintOp === OPS.eoFillStroke ||
          paintOp === OPS.closeFillStroke ||
          paintOp === OPS.closeEOFillStroke;

        const fills =
          paintOp === OPS.fill ||
          paintOp === OPS.eoFill ||
          paintOp === OPS.fillStroke ||
          paintOp === OPS.eoFillStroke ||
          paintOp === OPS.closeFillStroke ||
          paintOp === OPS.closeEOFillStroke;

        if (fills) {
          const rect = clipped(box);
          if (rect) shapes.push({ rect, paint: 'fill', color: state.fill, lineWidth: 0, axisAligned });
        }
        if (strokes) {
          const half = (state.lineWidth * scale) / 2;
          const rect = clipped({ x0: box.x0 - half, y0: box.y0 - half, x1: box.x1 + half, y1: box.y1 + half });
          if (rect) {
            shapes.push({
              rect,
              paint: 'stroke',
              color: state.stroke,
              lineWidth: Math.max(state.lineWidth * scale, 0.25),
              axisAligned,
            });
          }
        }
        break;
      }

      case OPS.paintImageXObject:
      case OPS.paintInlineImageXObject:
      case OPS.paintImageMaskXObject:
      case OPS.paintImageXObjectRepeat: {
        const rect = clipped(boxOf(state.ctm, 0, 0, 1, 1));
        if (!rect) break;

        let nativeWidth = 0;
        let nativeHeight = 0;
        if (fn === OPS.paintImageXObject || fn === OPS.paintImageXObjectRepeat) {
          nativeWidth = Number((args as unknown[])[1]) || 0;
          nativeHeight = Number((args as unknown[])[2]) || 0;
        } else {
          const image = (args as { width?: number; height?: number }[])[0];
          nativeWidth = image?.width ?? 0;
          nativeHeight = image?.height ?? 0;
        }

        images.push({ rect, nativeWidth, nativeHeight });
        break;
      }

      /* ------------------------------------------------ text positioning */
      case OPS.beginText:
        textMatrix = IDENTITY;
        lineMatrix = IDENTITY;
        break;

      case OPS.setTextMatrix:
        textMatrix = lineMatrix = Array.from((args as unknown[])[0] as ArrayLike<number>).slice(0, 6) as Matrix;
        break;

      case OPS.setLeadingMoveText:
      case OPS.moveText: {
        const [tx, ty] = args as number[];
        if (fn === OPS.setLeadingMoveText) leading = -ty;
        textMatrix = lineMatrix = multiply(lineMatrix, [1, 0, 0, 1, tx, ty]);
        break;
      }

      case OPS.nextLine:
        textMatrix = lineMatrix = multiply(lineMatrix, [1, 0, 0, 1, 0, -leading]);
        break;

      case OPS.setTextRenderingMode:
        renderMode = Number((args as number[])[0]);
        break;

      case OPS.showText:
      case OPS.showSpacedText:
      case OPS.nextLineShowText:
      case OPS.nextLineSetSpacingShowText: {
        const [x, y] = apply(multiply(state.ctm, textMatrix), 0, 0);
        paints.push({
          x,
          y,
          color: renderMode === 1 || renderMode === 5 ? state.stroke : state.fill,
          // Mode 3 is invisible text — the OCR layer of a scanned page. It is
          // real text for searching, but drawing it in Word would double up.
          invisible: renderMode === 3 || renderMode === 7,
          letters: lettersOf(args as unknown[]),
        });
        break;
      }
    }
  }

  const { runs, sideways } = await readRuns(page, view, paints);

  return {
    pageNumber: page.pageNumber,
    width: viewport.width,
    height: viewport.height,
    runs,
    shapes,
    images,
    sideways,
    rotation,
  };
}

/** True when the path's segments are all horizontal or vertical on the page. */
function isAxisAligned(path: unknown, ctm: Matrix): boolean {
  if (!path || typeof (path as ArrayLike<number>).length !== 'number') return false;
  const data = path as ArrayLike<number>;

  let x = 0;
  let y = 0;
  let startX = 0;
  let startY = 0;

  for (let i = 0; i < data.length; ) {
    const op = data[i++];
    if (op === 0) {
      [x, y] = apply(ctm, data[i], data[i + 1]);
      [startX, startY] = [x, y];
      i += 2;
    } else if (op === 1) {
      const [nx, ny] = apply(ctm, data[i], data[i + 1]);
      if (Math.abs(nx - x) > 0.5 && Math.abs(ny - y) > 0.5) return false;
      [x, y] = [nx, ny];
      i += 2;
    } else if (op === 4) {
      if (Math.abs(startX - x) > 0.5 && Math.abs(startY - y) > 0.5) return false;
      [x, y] = [startX, startY];
    } else {
      // Curves are never table rules.
      return false;
    }
  }

  return true;
}

async function readRuns(
  page: PDFPageProxy,
  view: Matrix,
  paints: TextPaint[],
): Promise<{ runs: TextRun[]; sideways: Rect[] }> {
  const content = await page.getTextContent();
  const runs: TextRun[] = [];
  const sideways: Rect[] = [];

  for (const item of content.items) {
    if (!('str' in item)) continue;
    const text = withoutControls(item.str);
    if (text === '') continue;

    const [a, b, c, d, e, f] = item.transform as number[];
    const matrix = multiply(view, [a, b, c, d, e, f]);
    // Which way the text runs on the page as it is looked at, not in the file:
    // a landscape page is often an upright one with a note to turn it.
    const tilted = Math.abs(matrix[1]) > 0.01 || Math.abs(matrix[2]) > 0.01;
    const straight = !tilted || (Math.abs(matrix[0]) <= 0.01 && Math.abs(matrix[3]) <= 0.01);
    if (tilted || (matrix[0] < 0 && matrix[3] > 0)) {
      // Rotated text (a vertical label on a chart) cannot be expressed as a Word
      // run in the flow, so only its place is kept. Slanted text is left out:
      // what surrounds it is mostly other text.
      if (!straight || text.trim() === '' || nearestPaint(paints, matrix[4], matrix[5])?.invisible) continue;
      const along = item.width / (Math.hypot(a, b) || 1);
      sideways.push(boxOf(matrix, 0, -0.25, along, 0.95));
      continue;
    }

    const size = Math.abs(matrix[3]) || Math.abs(d);
    if (size < 1) continue;

    const [x, baseline] = apply(view, e, f);
    const style = content.styles[item.fontName];
    // Not a number for a Symbol font that is not embedded.
    const ascent = Number.isFinite(style?.ascent) ? style.ascent : 0.8;
    const descent = Number.isFinite(style?.descent) ? Math.abs(style.descent) : 0.2;

    let fontName: string | undefined;
    try {
      fontName = (page.commonObjs.get(item.fontName) as { name?: string } | undefined)?.name;
    } catch {
      fontName = undefined;
    }

    const paint = nearestPaint(paints, x, baseline);
    if (paint?.invisible) continue;

    const width = item.width * (Math.abs(view[0]) || 1);

    for (const part of splitByColor(text, x, x + width, baseline, paints) ?? [{ text, x0: x, x1: x + width, color: paint?.color ?? '#000000' }]) {
      runs.push({
        ...part,
        baseline,
        top: baseline - ascent * size,
        bottom: baseline + descent * size,
        size,
        font: parseFontName(fontName),
      });
    }
  }

  return { runs, sideways };
}

const withoutSpaces = (text: string) => text.replace(/\s+/g, '');

/** The letters of a show-text operation: glyphs, with numbers for kerning. */
function lettersOf(args: unknown[]): string {
  const glyphs = args.find(Array.isArray) as ({ unicode?: string } | number | null)[] | undefined;
  return withoutSpaces((glyphs ?? []).map((glyph) => (glyph && typeof glyph === 'object' ? (glyph.unicode ?? '') : '')).join(''));
}

/**
 * pdf.js joins neighbouring pieces of text even where the colour changes. Taking
 * the first one's colour for all of it hides a line that starts with a white
 * filler, so it is cut where the colour changes. Null when it is all one colour,
 * or when the pieces do not spell out the text.
 */
function splitByColor(
  text: string,
  x0: number,
  x1: number,
  baseline: number,
  paints: TextPaint[],
): { text: string; x0: number; x1: number; color: string }[] | null {
  const inside = paints
    .filter((paint) => paint.letters && !paint.invisible && Math.abs(paint.y - baseline) <= 1.5 && paint.x >= x0 - 1 && paint.x < x1)
    .sort((a, b) => a.x - b.x);
  // A piece can start before this text does, or go on after it.
  const earlier = paints
    .filter((paint) => paint.letters && !paint.invisible && Math.abs(paint.y - baseline) <= 1.5 && paint.x < x0 - 1)
    .reduce<TextPaint | null>((nearest, paint) => (nearest && nearest.x >= paint.x ? nearest : paint), null);
  const letters = withoutSpaces(text);
  const own = inside.map((paint) => paint.letters).join('');
  const from = [...letters].findIndex((_, index) => own.startsWith(letters.slice(index)) || letters.slice(index) === own);
  if (inside.length === 0 || from < 0) return null;
  if (from > 0) {
    if (!earlier?.letters.includes(letters.slice(0, from))) return null;
    inside.unshift({ ...earlier, x: x0, letters: letters.slice(0, from) });
  }
  if (inside.every((paint) => paint.color === inside[0].color)) return null;

  const parts: { text: string; x0: number; x1: number; color: string }[] = [];
  let at = 0;
  for (const paint of inside) {
    const start = at;
    for (let left = paint.letters.length; left > 0 && at < text.length; at++) if (text[at].trim() !== '') left--;
    while (at < text.length && text[at].trim() === '') at++;
    if (start === at) break;
    const last = parts.at(-1);
    if (last?.color === paint.color) {
      last.text += text.slice(start, at);
      continue;
    }
    if (last) last.x1 = paint.x;
    parts.push({ text: text.slice(start, at), x0: last ? paint.x : x0, x1, color: paint.color });
  }
  return parts;
}

/**
 * The text content API reports strings and positions; the operator list
 * reports colours. They describe the same show-text operations, so the colour
 * of a run is the one painted at (or just before) its origin on that baseline.
 */
function nearestPaint(paints: TextPaint[], x: number, y: number): TextPaint | undefined {
  let best: TextPaint | undefined;
  let bestDistance = Number.POSITIVE_INFINITY;

  for (const paint of paints) {
    if (Math.abs(paint.y - y) > 1.5) continue;
    const dx = x - paint.x;
    // Prefer an origin at or left of the run; a run can start mid-operation.
    const distance = dx >= -1 ? dx : 1000 - dx;
    if (distance < bestDistance) {
      bestDistance = distance;
      best = paint;
    }
  }

  return best;
}
