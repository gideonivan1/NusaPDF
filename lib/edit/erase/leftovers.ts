/**
 * A second opinion. pdf.js finds the letters of a page by its own reading of
 * the file and its fonts, and says whether any is still in an erased area, and
 * whether every other one is still where it was.
 */

import type { PDFPageProxy } from 'pdfjs-dist';
import type { Area } from './pictures';
import { CORE, coreOf, corners, type Dot, grown, IDENTITY, type Matrix, quadMeets, times } from './shapes';

interface Letter {
  text: string;
  /** The part that has to be seen for it to be read. */
  core: Dot[];
}

interface PdfjsGlyph {
  unicode?: string;
  width?: number;
  vmetric?: number[];
  isSpace?: boolean;
}

interface PdfjsFont {
  vertical?: boolean;
  fontMatrix?: number[];
  isType3Font?: boolean;
  defaultVMetrics?: number[];
}

/** How far the two readings of one place may lie apart, in points. */
const SLACK = 0.75;

export async function lettersOf(page: PDFPageProxy, OPS: Record<string, number>): Promise<Letter[]> {
  // 0 leaves the comments and form fields out, which are not the page's own.
  const list = await page.getOperatorList({ annotationMode: 0 });
  const out: Letter[] = [];
  const fresh = { ctm: IDENTITY as Matrix, font: null as PdfjsFont | null, size: 0, letterSpace: 0, wordSpace: 0, stretch: 1, leading: 0, rise: 0 };
  let state = fresh;
  const saved: (typeof fresh)[] = [];
  let line = IDENTITY;
  let text = IDENTITY;

  const nextLine = (x: number, y: number) => {
    line = times([1, 0, 0, 1, x, y], line);
    text = line;
  };
  const show = (glyphs: (PdfjsGlyph | number | null)[]) => {
    const { font, size, stretch, letterSpace, wordSpace, rise, ctm } = state;
    if (!font) return;
    const unit = font.fontMatrix?.[0] ?? 0.001;
    for (const glyph of glyphs) {
      let step: number;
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
        out.push({ text: glyph.unicode ?? '', core: corners(...core, times([size * stretch, 0, 0, size, 0, rise], times(text, ctm))) });
      }
      text = times(font.vertical ? [1, 0, 0, 1, 0, step] : [1, 0, 0, 1, step * stretch, 0], text);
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
      case OPS.beginText:
        line = IDENTITY;
        text = IDENTITY;
        break;
      case OPS.setFont:
        state = { ...state, font: await fontOf(page, args[0]), size: args[1] };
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
function fontOf(page: PDFPageProxy, id: string): Promise<PdfjsFont> {
  const objects = id.startsWith('g_') ? page.commonObjs : page.objs;
  return new Promise((resolve) => objects.get(id, resolve as never));
}

/** What stood in the areas, a line at a time. */
export function wordsIn(letters: Letter[], areas: Area[]): string[] {
  const out: string[] = [];
  let current = '';
  for (const { text, core } of letters) {
    if (areas.some((area) => quadMeets(core, area))) current += text;
    else if (current) {
      out.push(current);
      current = '';
    }
  }
  return [...out, current].map((words) => words.trim()).filter(Boolean);
}

/** Whether just what was in the areas is gone. */
export function isClean(before: Letter[], after: Letter[], areas: Area[]): boolean {
  if (after.some(({ core }) => areas.some((area) => quadMeets(core, grown(area, -SLACK))))) return false;
  // Letters are drawn in the same order, so the two lists run side by side.
  let at = 0;
  for (const { text, core } of before) {
    const next = after[at];
    if (next && next.text === text && Math.abs(next.core[0][0] - core[0][0]) < SLACK && Math.abs(next.core[0][1] - core[0][1]) < SLACK) {
      at++;
      continue;
    }
    if (!areas.some((area) => quadMeets(core, grown(area, SLACK)))) return false;
  }
  return at === after.length;
}
