/** The letters of a page as pdf.js reads them: what each says, and where and how it is drawn. */

import type { PDFPageProxy } from 'pdfjs-dist';
import { apply, CORE, coreOf, corners, type Dot, IDENTITY, type Matrix, times } from './erase/shapes';

/** How letters are painted. */
interface Paint {
  /** #rrggbb, or null where it is no plain colour. */
  color: string | null;
  stroke: string | null;
  alpha: number;
  /** 0 filled, 1 outlined, 2 both, 3 not at all; from 4 on also clipped to. */
  mode: number;
}

export interface Letter extends Paint {
  text: string;
  /** The part that has to be seen for it to be read. */
  core: Dot[];
  /** Which of the instructions that show text draws it, counted from 0. */
  op: number;
  /** The one before, if it stands wherever that one ended. */
  after: number | null;
  fontId: string;
  /** Its number in the font, and the character the browser draws it with. */
  code: number;
  char: string;
  /** For a font at a size of 1. */
  width: number;
  /** From a font at a size of 1 to the page. */
  placed: Matrix;
  /** Where the next letter would stand. */
  end: Dot;
  strokeWidth: number;
  /** Drawn through something that shows it only in part, or not always. */
  masked: boolean;
  /** Set along a line, in a font that a browser can draw. */
  plain: boolean;
}

interface PdfjsGlyph {
  unicode?: string;
  originalCharCode?: number;
  fontChar?: string;
  width?: number;
  vmetric?: number[];
  isSpace?: boolean;
  isInFont?: boolean;
  accent?: unknown;
}

export interface PdfjsFont {
  name?: string;
  loadedName?: string;
  fallbackName?: string;
  systemFontInfo?: { css?: string } | null;
  bold?: boolean;
  black?: boolean;
  italic?: boolean;
  missingFile?: boolean;
  vertical?: boolean;
  fontMatrix?: number[];
  isType3Font?: boolean;
  defaultVMetrics?: number[];
}

const PLAIN: Paint = { color: '#000000', stroke: '#000000', alpha: 1, mode: 0 };

export async function lettersOf(page: PDFPageProxy, OPS: Record<string, number>): Promise<Letter[]> {
  // 0 leaves the comments and form fields out, which are not the page's own.
  const list = await page.getOperatorList({ annotationMode: 0 });
  const out: Letter[] = [];
  const fresh = {
    ...PLAIN,
    ctm: IDENTITY as Matrix, font: null as PdfjsFont | null, fontId: '', lineWidth: 1, masked: false, mixed: false, over: 1, size: 0, letterSpace: 0, wordSpace: 0, stretch: 1, leading: 0, rise: 0,
  };
  let state = fresh;
  const saved: (typeof fresh)[] = [];
  let line = IDENTITY;
  let text = IDENTITY;
  let shown = -1;
  let placed = true;
  /** For each marked stretch, whether what is in it can be switched off. */
  const layers: boolean[] = [];

  const nextLine = (x: number, y: number) => {
    line = times([1, 0, 0, 1, x, y], line);
    text = line;
    placed = true;
  };
  const show = (glyphs: (PdfjsGlyph | number | null)[]) => {
    const op = ++shown;
    const after = placed ? null : op - 1;
    placed = false;
    const { font, size, stretch, letterSpace, wordSpace, rise, ctm } = state;
    if (!font) return;
    const unit = font.fontMatrix?.[0] ?? 0.001;
    for (const glyph of glyphs) {
      let step: number;
      let made: Letter | null = null;
      if (typeof glyph === 'number') step = (-glyph / 1000) * size;
      else if (!glyph) continue;
      else {
        const width = (glyph.width ?? 0) * unit;
        const spacing = letterSpace + (glyph.isSpace ? wordSpace : 0);
        let core = coreOf(width);
        if (font.vertical) {
          const [drop = -1000, right = (glyph.width ?? 0) / 2, high = 880] = glyph.vmetric ?? [font.defaultVMetrics?.[0], undefined, font.defaultVMetrics?.[2]];
          core = [width * 0.2 - right * unit, CORE.bottom - high * unit, width * 0.8 - right * unit, 0.7 - high * unit];
          step = drop * unit * size + spacing;
        } else step = width * size + spacing;
        if (font.isType3Font) core = [core[0], Math.abs(width) * 0.1, core[2], Math.abs(width) * 0.5];
        const at = times([size * stretch, 0, 0, size, 0, rise], times(text, ctm));
        const { color, stroke, alpha, mode, mixed, over, lineWidth, fontId } = state;
        made = {
          text: glyph.unicode ?? '',
          core: corners(...core, at),
          op, after, fontId, placed: at, width, color, stroke, alpha: alpha * over, mode,
          masked: state.masked || mixed || layers.includes(true),
          code: glyph.originalCharCode ?? -1,
          char: glyph.isInFont === false && !font.missingFile ? '' : (glyph.fontChar ?? ''),
          strokeWidth: lineWidth * Math.hypot(ctm[0], ctm[1]),
          plain: !font.vertical && !font.isType3Font && !glyph.accent,
          end: [0, 0],
        };
        out.push(made);
      }
      text = times(font.vertical ? [1, 0, 0, 1, 0, step] : [1, 0, 0, 1, step * stretch, 0], text);
      if (made) made.end = apply(times([1, 0, 0, 1, 0, rise], times(text, ctm)), [0, 0]);
    }
  };

  for (const [index, op] of list.fnArray.entries()) {
    const args = (list.argsArray[index] ?? []) as never[];
    switch (op) {
      case OPS.save:
        saved.push(state);
        break;
      case OPS.restore:
        state = saved.pop() ?? state;
        break;
      case OPS.transform:
        state = { ...state, ctm: times(args as unknown as Matrix, state.ctm) };
        break;
      case OPS.paintFormXObjectBegin:
        saved.push(state);
        if (args[0]) state = { ...state, ctm: times(Array.from(args[0] as ArrayLike<number>) as Matrix, state.ctm) };
        break;
      case OPS.paintFormXObjectEnd:
        state = saved.pop() ?? state;
        break;
      case OPS.beginGroup: {
        const { smask } = args[0] as { smask?: unknown };
        saved.push(state);
        state = { ...state, over: state.over * state.alpha, alpha: 1, masked: state.masked || Boolean(smask) };
        break;
      }
      case OPS.endGroup:
        state = saved.pop() ?? state;
        break;
      case OPS.beginMarkedContent:
        layers.push(false);
        break;
      case OPS.beginMarkedContentProps:
        layers.push((args[0] as string) === 'OC');
        break;
      case OPS.endMarkedContent:
        layers.pop();
        break;
      case OPS.beginText:
        line = IDENTITY;
        text = IDENTITY;
        placed = true;
        break;
      case OPS.setFont:
        state = { ...state, font: await fontOf(page, args[0]), fontId: args[0], size: args[1] };
        break;
      case OPS.setGState:
        for (const [key, value] of args[0] as [string, never][]) {
          if (key === 'ca') state = { ...state, alpha: value };
          else if (key === 'LW') state = { ...state, lineWidth: value };
          else if (key === 'SMask') state = { ...state, masked: Boolean(value) };
          else if (key === 'BM') state = { ...state, mixed: (value as string) !== 'source-over' };
          else if (key === 'Font') state = { ...state, font: await fontOf(page, value[0]), fontId: value[0], size: value[1] };
        }
        break;
      case OPS.setLineWidth:
        state = { ...state, lineWidth: args[0] };
        break;
      case OPS.setTextRenderingMode:
        state = { ...state, mode: args[0] };
        break;
      case OPS.setFillRGBColor:
        state = { ...state, color: args[0] };
        break;
      case OPS.setStrokeRGBColor:
        state = { ...state, stroke: args[0] };
        break;
      // A pattern, or nothing at all.
      case OPS.setFillColorN:
      case OPS.setFillTransparent:
        state = { ...state, color: null };
        break;
      case OPS.setStrokeColorN:
      case OPS.setStrokeTransparent:
        state = { ...state, stroke: null };
        break;
      case OPS.setCharSpacing:
        state = { ...state, letterSpace: args[0] };
        break;
      case OPS.setWordSpacing:
        state = { ...state, wordSpace: args[0] };
        break;
      case OPS.setHScale:
        state = { ...state, stretch: args[0] / 100 };
        break;
      case OPS.setLeading:
        state = { ...state, leading: args[0] };
        break;
      case OPS.setTextRise:
        state = { ...state, rise: args[0] };
        break;
      case OPS.moveText:
        nextLine(args[0], args[1]);
        break;
      case OPS.setLeadingMoveText:
        state = { ...state, leading: -args[1] };
        nextLine(args[0], args[1]);
        break;
      case OPS.setTextMatrix:
        line = Array.from((args.length === 1 ? args[0] : args) as ArrayLike<number>) as Matrix;
        text = line;
        placed = true;
        break;
      case OPS.nextLine:
        nextLine(0, -state.leading);
        break;
      case OPS.showText:
      case OPS.showSpacedText:
        show(args[0]);
        break;
      case OPS.nextLineShowText:
        nextLine(0, -state.leading);
        show(args[0]);
        break;
      case OPS.nextLineSetSpacingShowText:
        state = { ...state, wordSpace: args[0], letterSpace: args[1] };
        nextLine(0, -state.leading);
        show(args[2]);
        break;
    }
  }
  return out;
}

/** Fonts arrive on their own time. */
export function fontOf(page: PDFPageProxy, id: string): Promise<PdfjsFont> {
  const objects = id.startsWith('g_') ? page.commonObjs : page.objs;
  return new Promise((resolve) => objects.get(id, resolve as never));
}
