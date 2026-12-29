/** Sets the changed words of a line: what stayed keeps its letters and its place. */

import type { Metrics } from '../ink';
import type { Hold, Style, TextLine, Unit } from './lines';

export interface Glyph {
  text: string;
  /** Along the line, from where it started. */
  x: number;
  width: number;
  /** How far it moves the pen by itself. */
  advance: number;
  /** Its number in the document's own font. Null where that is not used, or for a gap. */
  code: number | null;
  char: string;
  style: number;
  /** One of our fonts, which it is set in instead. */
  file: string | null;
}

export interface Composed {
  glyphs: Glyph[];
  from: number;
  width: number;
  /** Letters a font of the document has not got. All it set in this line is then set in one of ours. */
  lacking: { font: string; letters: string[] }[];
}

const across = (style: Style) => Math.hypot(style.shape[0], style.shape[1]);

/** Units that stay, or what was typed in the place of some. */
type Step = { from: number; to: number; typed: string | null };

export function compose(line: TextLine, text: string, hold: Hold, metricsOf: (file: string) => Metrics): Composed {
  const { units, styles, fonts } = line;
  const steps = compared(units, text);
  const spaces = units.flatMap((unit, index) => (unit.text === ' ' && index + 1 < units.length ? [units[index + 1].x - unit.x] : []));
  const usual = spaces.length > 0 ? spaces.reduce((sum, space) => sum + space, 0) / spaces.length : null;

  // What is typed looks like what it replaces, or like what is before it.
  const styleAt = ({ from, to }: Step) => (units[from < to ? from : Math.max(0, from - 1)] ?? units[0]).style;
  const missing = new Map<string, Set<string>>();
  for (const step of steps) {
    const { font } = styles[styleAt(step)];
    for (const letter of step.typed ?? '') {
      if (letter === ' ' || fonts[font].letters.get(letter)?.char) continue;
      missing.set(font, (missing.get(font) ?? new Set()).add(letter));
    }
  }
  const fileOf = (style: number) => (missing.has(styles[style].font) ? fonts[styles[style].font].file : null);

  const glyphs: Glyph[] = [];
  let pen = 0;
  /** Letters of ours, or a space, or letters that the document's font is known to have. */
  const set = (letters: Iterable<string>, style: number) => {
    const look = styles[style];
    const file = fileOf(style);
    for (const letter of letters) {
      const known = file ? undefined : fonts[look.font].letters.get(letter);
      const spread = letter === ' ' && usual !== null;
      const advance = (file ? metricsOf(file).width(letter) : (known?.width ?? 0.25)) * across(look);
      const width = spread ? usual : advance;
      glyphs.push({ text: letter, x: pen, width, advance, code: known?.code ?? null, char: file ? letter : (known?.char ?? ''), style, file });
      pen += width + (spread ? 0 : look.spacing);
    }
  };
  const kept = (from: number, to: number) => {
    for (const [index, unit] of units.slice(from, to).entries()) {
      if (fileOf(unit.style)) {
        set(unit.text, unit.style);
        continue;
      }
      const { text: letter, width, code, char, style } = unit;
      glyphs.push({ text: letter, x: pen, width, advance: width, code, char, style, file: null });
      // As far from the next as it was.
      const next = units[from + index + 1];
      pen += next ? next.x - unit.x : unit.end - unit.x;
    }
  };
  for (const step of steps) {
    if (step.typed === null) kept(step.from, step.to);
    else set(step.typed, styleAt(step));
  }

  /* The edge that is to stay. */
  const last = glyphs.at(-1);
  let width = last ? last.x + last.width : 0;
  const gaps = glyphs.filter((glyph) => glyph.text === ' ').length;
  let from = 0;
  if (hold === 'both' && gaps > 0 && usual) {
    // Spaces give and take, within what still looks like a line of words.
    const each = Math.min(usual * 1.5, Math.max(-usual * 0.35, (line.width - width) / gaps));
    let shift = 0;
    for (const glyph of glyphs) {
      glyph.x += shift;
      if (glyph.text === ' ') shift += each;
    }
    width += shift;
  } else if (hold === 'right' || hold === 'center') {
    from = (line.width - width) * (hold === 'right' ? 1 : 0.5);
    for (const glyph of glyphs) glyph.x += from;
  }
  return { glyphs, from, width, lacking: [...missing].map(([font, letters]) => ({ font, letters: [...letters] })) };
}

/** Word by word, so that a word between two changed ones keeps its look; then letter by letter within what changed. */
function compared(units: Unit[], text: string): Step[] {
  const words: { from: number; to: number; text: string }[] = [];
  for (const [index, unit] of units.entries()) {
    const last = words.at(-1);
    if (last && (last.text.trim() === '') === (unit.text.trim() === '')) {
      last.to = index + 1;
      last.text += unit.text;
    } else words.push({ from: index, to: index + 1, text: unit.text });
  }
  const typed = text.match(/\s+|\S+/g) ?? [];

  // The most that can stay, in order. Spaces only count for a little.
  const best = Array.from({ length: words.length + 1 }, () => new Float64Array(typed.length + 1));
  for (let i = words.length - 1; i >= 0; i--) {
    for (let j = typed.length - 1; j >= 0; j--) {
      const same = words[i].text === typed[j] ? best[i + 1][j + 1] + (typed[j].trim() ? typed[j].length : 0.1) : 0;
      best[i][j] = Math.max(same, best[i + 1][j], best[i][j + 1]);
    }
  }

  const steps: Step[] = [];
  const keep = (from: number, to: number) => {
    const last = steps.at(-1);
    if (from === to) return;
    if (last?.typed === null && last.to === from) last.to = to;
    else steps.push({ from, to, typed: null });
  };
  const change = (from: number, to: number, words: string) => {
    let [head, taken] = [from, 0];
    while (head < to && words.startsWith(units[head].text, taken)) taken += units[head++].text.length;
    let [tail, until] = [to, words.length];
    while (tail > head && until - units[tail - 1].text.length >= taken && words.endsWith(units[tail - 1].text, until)) until -= units[--tail].text.length;
    keep(from, head);
    if (head < tail || taken < until) steps.push({ from: head, to: tail, typed: words.slice(taken, until).normalize('NFC') });
    keep(tail, to);
  };
  let [i, j, from, since] = [0, 0, 0, 0];
  const settle = () => change(words[from]?.from ?? units.length, words[i]?.from ?? units.length, typed.slice(since, j).join(''));
  while (i < words.length && j < typed.length) {
    if (words[i].text === typed[j] && best[i][j] === best[i + 1][j + 1] + (typed[j].trim() ? typed[j].length : 0.1)) {
      settle();
      keep(words[i].from, words[i].to);
      [from, since] = [++i, ++j];
    } else if (best[i + 1][j] >= best[i][j + 1]) i++;
    else j++;
  }
  [i, j] = [words.length, typed.length];
  settle();
  return steps;
}

/** Letters that follow each other in one look. */
export function runsOf(glyphs: Glyph[]): Glyph[][] {
  const out: Glyph[][] = [];
  for (const glyph of glyphs) {
    const run = out.at(-1);
    if (run && run[0].style === glyph.style) run.push(glyph);
    else out.push([glyph]);
  }
  return out;
}
