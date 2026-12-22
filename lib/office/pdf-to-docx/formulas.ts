/**
 * Formulas, before lines are made of a page's text.
 *
 * A PDF places the parts of a formula one by one: an index sits a little lower,
 * a numerator higher. Taken as lines of text they end up below each other. Here
 * an index becomes part of the line it belongs to, as Word's own subscript or
 * superscript, and what Word's text cannot express — a fraction, a sum with its
 * limits, cases behind a brace — becomes one picture that stands in the line.
 */

import type { PageContent, Rect, Shape, TextRun } from '@/lib/pdf/page-content';

/** Stands in the text for a formula that is a picture. */
export const FORMULA = '\uFFFC';

const MATH_FONT = /math|^cm(mi|sy|ex)|stix|xits|asana|euclid|^mt ?extra/i;
const MATH_LETTER = /[\u{1D400}-\u{1D7FF}∑∏∫√∂∞≤≥≠≈±×÷∈∀∃∇]/u;
/** Signs and numbers, which belong to a formula only where it goes on after them. */
const NEUTRAL = /^[\s\d.,:;()[\]{}|+\-−–=<>/*·%′'!]*$/;
const LARGE_SIGN = /[∑∏∫⋃⋂]|^(lim|max|min)$/;
const TALL_BRACKET = /[{}()[\]|⎧⎨⎩⎡⎣⎛⎝]/;

const isBlank = (text: string) => text.trim() === '';
const isMath = (run: TextRun) => MATH_FONT.test(run.font.family) || MATH_LETTER.test(run.text);
const centre = (a: number, b: number) => (a + b) / 2;
const overlap = (a: { x0: number; x1: number }, b: { x0: number; x1: number }) => Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0);

interface Script {
  host: TextRun;
  kind: 'sub' | 'super';
}

interface Formula {
  host: TextRun;
  runs: Set<TextRun>;
  shapes: Set<Shape>;
  /** Several rows of full-size text, as in cases. */
  rows: boolean;
}

export function readFormulas(content: PageContent): PageContent {
  // Sizes and baselines read by OCR are too rough to tell an index by.
  if (content.pictures) return content;
  const runs = content.runs.filter((run) => !isBlank(run.text));
  const { scripts, stacked } = findScripts(runs);
  const formulas = [
    ...stacked,
    ...findFractions(runs, content.shapes, scripts),
    ...findRows(runs, scripts),
    ...findLimits(runs, scripts),
    ...findRoots(runs, content.shapes),
  ];
  if (scripts.size === 0 && formulas.length === 0) return content;

  const whole = joinFormulas(formulas, runs, scripts);
  const inFormula = new Map<TextRun, Formula>();
  for (const formula of whole) for (const run of formula.runs) inFormula.set(run, formula);
  const areas = new Map(whole.map((formula) => [formula, areaOf(formula)]));

  const out: TextRun[] = [];
  for (const run of content.runs) {
    if (inFormula.has(run)) continue;
    if (isBlank(run.text)) {
      const x = centre(run.x0, run.x1);
      if ([...areas.values()].some((rect) => x > rect.x0 && x < rect.x1 && run.baseline > rect.y0 && run.baseline < rect.y1)) continue;
    }
    const script = scripts.get(run);
    if (!script) {
      out.push(run);
      continue;
    }
    const { baseline, size, top, bottom } = script.host;
    // A prime is raised by its own shape.
    const prime = /^[′″‴]+$/.test(run.text.trim());
    out.push({ ...run, baseline, size, top, bottom, script: prime ? undefined : script.kind });
  }
  for (const [formula, rect] of areas) {
    out.push({ ...formula.host, text: FORMULA, x0: rect.x0, x1: rect.x1, formula: rect });
  }

  const drawn = new Set(whole.flatMap((formula) => [...formula.shapes]));
  return { ...content, runs: out, shapes: content.shapes.filter((shape) => !drawn.has(shape)) };
}

/* ------------------------------------------------------------- indices */

function findScripts(runs: TextRun[]): { scripts: Map<TextRun, Script>; stacked: Formula[] } {
  const scripts = new Map<TextRun, Script>();
  const stacked: Formula[] = [];
  const sorted = [...runs].sort((a, b) => a.x0 - b.x0);

  const kindOf = (run: TextRun, host: TextRun): Script['kind'] | null => {
    if (run.size > host.size * 0.8) return null;
    const drop = (run.baseline - host.baseline) / host.size;
    if (drop >= 0.05 && drop <= 0.45) return 'sub';
    if (drop <= -0.15 && drop >= -0.7) return 'super';
    return null;
  };

  for (const run of sorted) {
    if ([...run.text.trim()].length > 14 || run.text.trim().split(/\s+/).length > 3) continue;
    const before = sorted
      .filter((other) => other !== run && Math.abs(other.baseline - run.baseline) < other.size)
      .map((other) => ({ other, gap: run.x0 - other.x1 }))
      .filter(({ other, gap }) => gap <= 0.35 * other.size && gap >= -0.35 * other.size && other.x0 < run.x0 + 0.1)
      .sort((a, b) => Math.abs(a.gap) - Math.abs(b.gap));

    for (const { other } of before) {
      const script = scripts.get(other);
      if (script) {
        // The index goes on, in a piece of its own.
        if (Math.abs(other.baseline - run.baseline) <= 1 && Math.abs(other.size - run.size) <= 0.6) {
          scripts.set(run, script);
          break;
        }
        // An index of an index is beyond Word's text.
        if (kindOf(run, other)) {
          stacked.push({ host: script.host, runs: new Set([script.host, other, run]), shapes: new Set(), rows: false });
          break;
        }
        continue;
      }
      const kind = kindOf(run, other);
      if (kind) {
        scripts.set(run, { host: other, kind });
        break;
      }
    }
    if (scripts.has(run) || before.length > 0 || !/^[\d*†‡]{1,3}$/.test(run.text.trim())) continue;
    // The number of a footnote stands before its text.
    const after = sorted.find((other) => other.x0 >= run.x1 - 0.5 && other.x0 - run.x1 <= 0.35 * other.size && kindOf(run, other) === 'super');
    if (after) scripts.set(run, { host: after, kind: 'super' });
  }

  // Above and below at the same place: Word writes one after the other.
  const attached = [...scripts];
  for (const [a, first] of attached) {
    if (first.kind !== 'sub') continue;
    for (const [b, second] of attached) {
      if (second.kind !== 'super' || second.host !== first.host) continue;
      if (overlap(a, b) < 0.3 * Math.min(a.x1 - a.x0, b.x1 - b.x0)) continue;
      stacked.push({ host: first.host, runs: new Set([first.host, a, b]), shapes: new Set(), rows: false });
    }
  }
  return { scripts, stacked };
}

/* ----------------------------------------------------------- fractions */

const isBar = ({ rect, paint, axisAligned, lineWidth }: Shape) =>
  axisAligned && rect.y1 - rect.y0 <= (paint === 'fill' ? 1.6 : lineWidth + 1) && rect.x1 - rect.x0 >= 3 && rect.x1 - rect.x0 <= 300;

function findFractions(runs: TextRun[], shapes: Shape[], scripts: Map<TextRun, Script>): Formula[] {
  const found: { bar: Shape; y: number; parts: TextRun[]; host: TextRun | undefined }[] = [];

  for (const bar of shapes.filter(isBar)) {
    const { x0, x1 } = bar.rect;
    const y = centre(bar.rect.y0, bar.rect.y1);
    // The rules of a table meet others; the bar of a fraction stands alone.
    if (shapes.some((other) => other !== bar && other.axisAligned && other.rect.x1 - other.rect.x0 <= 2 && other.rect.y1 - other.rect.y0 > 6 && other.rect.x0 <= x1 + 1 && other.rect.x1 >= x0 - 1 && other.rect.y0 <= y + 1 && other.rect.y1 >= y - 1)) continue;

    const over = runs.filter((run) => run.x0 >= x0 - 3 && run.x1 <= x1 + 3);
    const above = over.filter((run) => y - run.baseline >= 0.12 * run.size && y - run.baseline <= 1.1 * run.size);
    const below = over.filter((run) => run.baseline - y >= 0.5 * run.size && run.baseline - y <= 1.5 * run.size);
    if (above.length === 0 || below.length === 0) continue;

    const parts = [...above, ...below];
    const host = runs
      .filter((run) => !parts.includes(run) && !scripts.has(run))
      .filter((run) => (run.baseline - y) / run.size >= 0.15 && (run.baseline - y) / run.size <= 0.42)
      .filter((run) => Math.max(run.x0 - x1, x0 - run.x1) <= 1.2 * run.size)
      .sort((a, b) => Math.max(a.x0 - x1, x0 - a.x1) - Math.max(b.x0 - x1, x0 - b.x1))[0];
    found.push({ bar, y, parts, host });
  }

  return found.flatMap(({ bar, y, parts, host }) => {
    // One beside another fraction, as in a product of two, shares its line.
    const beside = found.find((other) => other.host && other.bar !== bar && Math.abs(other.y - y) <= 1 && -overlap(other.bar.rect, bar.rect) < 30);
    const line = host ?? beside?.host;
    return line ? [{ host: line, runs: new Set(parts), shapes: new Set([bar]), rows: false }] : [];
  });
}

/* ------------------------------------------ cases, limits, and roots */

function findRows(runs: TextRun[], scripts: Map<TextRun, Script>): Formula[] {
  const full = runs.filter((run) => isMath(run) && !scripts.has(run));
  return full
    .filter((host) => TALL_BRACKET.test(host.text))
    .flatMap((host) => {
      const beside = full.filter((run) => {
        const away = Math.abs(run.baseline - host.baseline) / host.size;
        return run !== host && away > 0.3 && away < 1.6 && run.x0 - host.x1 > -0.3 * host.size && run.x0 - host.x1 < 1.5 * host.size;
      });
      const both = beside.some((run) => run.baseline < host.baseline) && beside.some((run) => run.baseline > host.baseline);
      return both ? [{ host, runs: new Set([host, ...beside]), shapes: new Set<Shape>(), rows: true }] : [];
    });
}

function findLimits(runs: TextRun[], scripts: Map<TextRun, Script>): Formula[] {
  return runs
    .filter((host) => LARGE_SIGN.test(host.text.trim()) && !scripts.has(host))
    .flatMap((host) => {
      const limits = runs.filter((run) => {
        const away = Math.abs(run.baseline - host.baseline) / host.size;
        const x = centre(run.x0, run.x1);
        return run.size <= host.size * 0.8 && away >= 0.5 && away <= 1.9 && x >= host.x0 - 4 && x <= host.x1 + 4;
      });
      return limits.length > 0 ? [{ host, runs: new Set([host, ...limits]), shapes: new Set<Shape>(), rows: false }] : [];
    });
}

function findRoots(runs: TextRun[], shapes: Shape[]): Formula[] {
  const bars = shapes.filter(isBar);
  return runs
    .filter((run) => run.text.includes('√'))
    .flatMap((host) => {
      const bar = bars.find(({ rect }) => {
        const above = (host.baseline - rect.y0) / host.size;
        return above >= 0.5 && above <= 1.8 && rect.x0 >= host.x0 && rect.x0 <= host.x1 + 3;
      });
      if (!bar) return [];
      const under = runs.filter((run) => overlap(run, bar.rect) > 0 && run.baseline > bar.rect.y0 && run.baseline < host.baseline + host.size * 0.8);
      return [{ host, runs: new Set([host, ...under]), shapes: new Set([bar]), rows: false }];
    });
}

/* ------------------------------------------------------ whole formulas */

function areaOf({ runs, shapes }: Formula): Rect {
  const rects = [
    ...[...runs].map((run): Rect => {
      const large = LARGE_SIGN.test(run.text) || (isMath(run) && TALL_BRACKET.test(run.text));
      return {
        x0: run.x0 - 1,
        x1: run.x1 + 1,
        y0: run.baseline - run.size * (large ? 1 : 0.8) - 0.8,
        y1: run.baseline + run.size * (large ? 0.4 : 0.26) + 0.8,
      };
    }),
    ...[...shapes].map(({ rect }) => rect),
  ];
  return {
    x0: Math.min(...rects.map((rect) => rect.x0)),
    y0: Math.min(...rects.map((rect) => rect.y0)),
    x1: Math.max(...rects.map((rect) => rect.x1)),
    y1: Math.max(...rects.map((rect) => rect.y1)),
  };
}

/** Lets each formula take in the rest of itself, and joins those that meet. */
function joinFormulas(formulas: Formula[], runs: TextRun[], scripts: Map<TextRun, Script>): Formula[] {
  const whole = formulas.map((formula) => ({ ...formula, runs: new Set(formula.runs), shapes: new Set(formula.shapes) }));

  for (let i = 0; i < whole.length; i++) {
    grow(whole[i], runs, scripts);
    for (let j = 0; j < i; j++) {
      const [a, b] = [whole[j], whole[i]];
      const near = areaOf(a);
      const rect = areaOf(b);
      const meet = [...b.runs].some((run) => a.runs.has(run)) || (overlap(near, rect) > -2 && Math.min(near.y1, rect.y1) - Math.max(near.y0, rect.y0) > 2);
      if (!meet) continue;
      for (const run of b.runs) a.runs.add(run);
      for (const shape of b.shapes) a.shapes.add(shape);
      a.rows ||= b.rows;
      whole.splice(i, 1);
      // The joined one may reach further, and meet others.
      const [again] = whole.splice(j, 1);
      whole.push(again);
      i = j - 1;
      break;
    }
  }
  return whole;
}

function grow(formula: Formula, runs: TextRun[], scripts: Map<TextRun, Script>): void {
  const { host } = formula;
  const add = (run: TextRun) => {
    formula.runs.add(run);
    for (const [script, { host: base }] of scripts) if (base === run) formula.runs.add(script);
  };
  for (const run of [...formula.runs]) add(run);

  for (let size = -1; size !== formula.runs.size; ) {
    size = formula.runs.size;
    const rect = areaOf(formula);

    for (const run of runs) {
      if (formula.runs.has(run)) continue;
      const x = centre(run.x0, run.x1);
      const y = run.baseline - run.size * 0.3;
      const inside = y > rect.y0 && y < rect.y1;
      if (inside && x > rect.x0 && x < rect.x1) add(run);
      else if (inside && formula.rows && isMath(run) && -overlap(run, rect) < 3 * host.size) add(run);
    }

    // Along its line, as long as what follows is mathematics.
    const line = runs.filter((run) => !formula.runs.has(run) && Math.abs(run.baseline - host.baseline) <= 0.1 * host.size);
    const scriptsOf = (run: TextRun) => [...scripts].filter(([, { host: base }]) => base === run).map(([script]) => script);
    for (const side of [-1, 1]) {
      const edge = areaOf(formula);
      let at = side < 0 ? edge.x0 : edge.x1;
      const passed: TextRun[] = [];
      const outward = line
        .filter((run) => (side < 0 ? run.x1 <= edge.x0 + 3 : run.x0 >= edge.x1 - 3))
        .sort((a, b) => side * (a.x0 - b.x0));
      for (const run of outward) {
        const reach = [run, ...scriptsOf(run)];
        const gap = side < 0 ? at - Math.max(...reach.map(({ x1 }) => x1)) : run.x0 - at;
        if (gap > 0.9 * host.size) break;
        if (!isMath(run) && !NEUTRAL.test(run.text)) break;
        passed.push(run);
        if (isMath(run)) for (const each of passed.splice(0)) add(each);
        at = side < 0 ? run.x0 : Math.max(...reach.map(({ x1 }) => x1));
      }
    }
  }
}
