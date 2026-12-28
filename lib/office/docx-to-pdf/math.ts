/**
 * Word equations (Office Math, `m:oMath`).
 *
 * Reading: the markup becomes a small tree of fractions, scripts, sums, and
 * so on. Setting: each node becomes a box with a width, a height, and a
 * depth around a baseline, the way Word builds an equation from the
 * constants inside Cambria Math. Those constants (`K` below) were read from
 * the font and checked against Word's own PDF export of some fifty kinds of
 * equation: baselines, rules, and limits land within a fraction of a point.
 *
 * Cambria Math cannot ship with NusaPDF. Letters are drawn with Caladea,
 * Cambria's open twin, and Greek with Liberation Serif, at Cambria Math's
 * widths (math-metrics.ts), so an equation is real, searchable text;
 * rules, roots, and tall brackets are drawn as shapes.
 */

import type { Face } from './fonts';
import type { DrawOp } from './layout';
import { MATH_CORNERS, MATH_GLYPHS, MATH_SIZES, MATH_UNITS } from './math-metrics';
import type { RunProps } from './styles';
import { child, children, localName, num as number, toggle, val } from './xml';

/* ==========================================================================
   Model
   ========================================================================== */

/** `text` is ordinary text inside an equation, in its own font. */
type Letters = 'italic' | 'upright' | 'bold' | 'boldItalic' | 'text';

export type MathNode =
  | { k: 'run'; text: string; letters: Letters; props: RunProps }
  | { k: 'break' }
  | { k: 'script'; base: MathNode[]; sub?: MathNode[]; sup?: MathNode[]; before: boolean }
  | { k: 'fraction'; top: MathNode[]; bottom: MathNode[]; type: 'bar' | 'noBar' | 'skw' | 'lin'; props: RunProps }
  | { k: 'nary'; sign: string; sub?: MathNode[]; sup?: MathNode[]; body: MathNode[]; stacked: boolean; props: RunProps }
  | { k: 'fence'; open: string; close: string; between: string; grow: boolean; parts: MathNode[][]; props: RunProps }
  | { k: 'grid'; rows: MathNode[][][]; align: ('left' | 'center' | 'right')[]; equations: boolean; tags: (MathNode[] | undefined)[] }
  | { k: 'root'; degree?: MathNode[]; body: MathNode[]; props: RunProps }
  | { k: 'accent'; mark: string; body: MathNode[]; props: RunProps }
  | { k: 'rule'; above: boolean; body: MathNode[]; props: RunProps }
  | { k: 'limit'; above: boolean; body: MathNode[]; limit: MathNode[] }
  | { k: 'function'; name: MathNode[]; body: MathNode[] }
  | { k: 'brace'; mark: string; above: boolean; body: MathNode[]; props: RunProps }
  | { k: 'frame'; sides: { top: boolean; bottom: boolean; left: boolean; right: boolean }; body: MathNode[]; props: RunProps }
  | { k: 'phantom'; shown: boolean; body: MathNode[] };

export type MathAlign = 'left' | 'right' | 'center' | 'centerGroup';

/* ==========================================================================
   Reading
   ========================================================================== */

/** Resolves an element's `w:rPr` (or its absence) to full run formatting. */
type Resolve = (rPr: Element | undefined) => RunProps;

export function readMath(element: Element | undefined, resolve: Resolve): MathNode[] {
  const out: MathNode[] = [];
  for (const node of children(element)) {
    const name = localName(node);
    // Properties, and text a tracked change took out.
    if (name.endsWith('Pr') || name === 'del' || name === 'moveFrom') continue;
    out.push(...readNode(node, name, resolve));
  }
  return out;
}

function readNode(node: Element, name: string, resolve: Resolve): MathNode[] {
  const setup = child(node, `${name}Pr`);
  const props = () => resolve(child(child(setup, 'ctrlPr'), 'rPr'));
  const inside = (part: string) => readMath(child(node, part), resolve);
  const optional = (part: string, hide?: string) => {
    const nodes = hide && toggle(child(setup, hide)) ? [] : inside(part);
    return nodes.length > 0 ? nodes : undefined;
  };
  /** A character setting; written but empty means "none". */
  const mark = (part: string, fallback: string) => {
    const set = child(setup, part);
    return set ? (val(set) ?? '') : fallback;
  };

  switch (name) {
    case 'r':
      return readRun(node, resolve);
    case 'sSub':
      return [{ k: 'script', base: inside('e'), sub: optional('sub'), before: false }];
    case 'sSup':
      return [{ k: 'script', base: inside('e'), sup: optional('sup'), before: false }];
    case 'sSubSup':
    case 'sPre':
      return [{ k: 'script', base: inside('e'), sub: optional('sub'), sup: optional('sup'), before: name === 'sPre' }];
    case 'f': {
      const type = val(child(setup, 'type'));
      return [{ k: 'fraction', top: inside('num'), bottom: inside('den'), type: type === 'noBar' || type === 'skw' || type === 'lin' ? type : 'bar', props: props() }];
    }
    case 'nary': {
      const sign = mark('chr', '∫') || '∫';
      const place = val(child(setup, 'limLoc'));
      return [
        {
          k: 'nary',
          sign,
          sub: optional('sub', 'subHide'),
          sup: optional('sup', 'supHide'),
          body: inside('e'),
          stacked: place ? place === 'undOvr' : !INTEGRALS[sign],
          props: props(),
        },
      ];
    }
    case 'd':
      return [
        {
          k: 'fence',
          open: mark('begChr', '('),
          close: mark('endChr', ')'),
          between: mark('sepChr', '|'),
          grow: toggle(child(setup, 'grow')) !== false,
          parts: children(node, 'e').map((part) => readMath(part, resolve)),
          props: props(),
        },
      ];
    case 'm': {
      const align: ('left' | 'center' | 'right')[] = [];
      for (const column of children(child(setup, 'mcs'), 'mc')) {
        const settings = child(column, 'mcPr');
        const side = val(child(settings, 'mcJc'));
        for (let n = number(val(child(settings, 'count'))) ?? 1; n > 0 && align.length < 64; n--) align.push(side === 'left' || side === 'right' ? side : 'center');
      }
      const rows = children(node, 'mr').map((row) => children(row, 'e').map((part) => readMath(part, resolve)));
      return [{ k: 'grid', rows, align, equations: false, tags: [] }];
    }
    case 'eqArr': {
      const tags: (MathNode[] | undefined)[] = [];
      const rows = children(node, 'e').map((part, index) => {
        const { body, tag } = splitTag(readMath(part, resolve));
        tags[index] = tag;
        return splitAt(body, '&');
      });
      return [{ k: 'grid', rows, align: [], equations: true, tags }];
    }
    case 'rad':
      return [{ k: 'root', degree: optional('deg', 'degHide'), body: inside('e'), props: props() }];
    case 'acc':
      return [{ k: 'accent', mark: mark('chr', '\u0302'), body: inside('e'), props: props() }];
    case 'bar':
      return [{ k: 'rule', above: val(child(setup, 'pos')) === 'top', body: inside('e'), props: props() }];
    case 'limLow':
    case 'limUpp':
      return [{ k: 'limit', above: name === 'limUpp', body: inside('e'), limit: inside('lim') }];
    case 'func':
      return [{ k: 'function', name: inside('fName'), body: inside('e') }];
    case 'groupChr':
      return [{ k: 'brace', mark: mark('chr', '⏟'), above: val(child(setup, 'pos')) === 'top', body: inside('e'), props: props() }];
    case 'borderBox': {
      const shown = (side: string) => toggle(child(setup, side)) !== true;
      return [{ k: 'frame', sides: { top: shown('hideTop'), bottom: shown('hideBot'), left: shown('hideLeft'), right: shown('hideRight') }, body: inside('e'), props: props() }];
    }
    case 'phant':
      return [{ k: 'phantom', shown: toggle(child(setup, 'show')) !== false, body: inside('e') }];
    default:
      // Mere wrappers, and anything unknown: what they hold still shows.
      return readMath(node, resolve);
  }
}

function readRun(node: Element, resolve: Resolve): MathNode[] {
  // m:rPr says how the letters look in an equation, w:rPr is ordinary formatting.
  const formats = children(node, 'rPr');
  const math = formats.find((format) => ['sty', 'nor', 'scr', 'lit', 'brk', 'aln'].some((name) => child(format, name) && !isWord(child(format, name)!)));
  const props = resolve(formats.find((format) => format !== math && children(format).length > 0));
  if (props.vanish) return [];
  const style = val(child(math, 'sty'));
  const bold = style ? style === 'b' || style === 'bi' : Boolean(props.bold);
  const slanted = style ? style === 'i' || style === 'bi' : true;
  const letters: Letters = toggle(child(math, 'nor'))
    ? 'text'
    : val(child(math, 'scr')) === 'double-struck'
      ? 'bold'
      : bold
        ? slanted ? 'boldItalic' : 'bold'
        : slanted ? 'italic' : 'upright';

  const out: MathNode[] = [];
  if (child(math, 'brk')) out.push({ k: 'break' });
  for (const part of children(node)) {
    const name = localName(part);
    if (name === 't' && part.textContent) out.push({ k: 'run', text: part.textContent, letters, props });
    else if (name === 'br' || name === 'cr') out.push({ k: 'break' });
    else if (name === 'tab') out.push({ k: 'run', text: '\u2003', letters, props });
  }
  return out;
}

const isWord = (element: Element) => (element.nodeName ?? '').startsWith('w:');

/** Splits a list at a marker character typed in its top-level text. */
function splitAt(nodes: MathNode[], marker: string): MathNode[][] {
  const out: MathNode[][] = [[]];
  for (const node of nodes) {
    if (node.k !== 'run' || node.letters === 'text') {
      out[out.length - 1].push(node);
      continue;
    }
    node.text.split(marker).forEach((text, index) => {
      if (index > 0) out.push([]);
      if (text) out[out.length - 1].push({ ...node, text });
    });
  }
  return out;
}

/** Word keeps an equation's number behind a `#`: `E=mc^2#(1)`. */
function splitTag(nodes: MathNode[]): { body: MathNode[]; tag?: MathNode[] } {
  const [body, ...rest] = splitAt(nodes, '#');
  return rest.length > 0 ? { body, tag: rest.flat() } : { body };
}

/** Run formatting of every font an equation is drawn with. */
export function mathFonts(nodes: MathNode[]): RunProps[] {
  const out = [faceProps('upright'), faceProps('italic')];
  const visit = (value: unknown) => {
    if (Array.isArray(value)) value.forEach(visit);
    else if (value && typeof value === 'object') {
      const node = value as MathNode;
      if (node.k === 'run') out.push(node.letters === 'text' ? textProps(node.props) : faceProps(node.letters));
      else if (node.k) for (const [key, part] of Object.entries(node)) if (key !== 'props') visit(part);
    }
  };
  visit(nodes);
  return out;
}

/** What an equation's characters are drawn with; their widths are in math-metrics.ts. */
const faceProps = (letters: Letters): RunProps => ({
  font: 'Cambria',
  bold: letters === 'bold' || letters === 'boldItalic',
  italic: letters === 'italic' || letters === 'boldItalic',
});

/** Ordinary text in an equation: its own font, or Cambria Math where none is named. */
const textProps = (props: RunProps): RunProps => (!props.font || /cambria math/i.test(props.font) ? { ...props, font: 'Cambria Math', fontTheme: undefined } : props);

/* ==========================================================================
   Measurements
   ========================================================================== */

/** The MATH constants of Cambria Math, per em. */
const K = {
  leading: 300 / 2048,
  axis: 585 / 2048,
  xHeight: 973 / 2048,
  subDown: 418 / 2048,
  subDrop: 320 / 2048,
  supUp: 750 / 2048,
  supDrop: 460 / 2048,
  scriptGap: 300 / 2048,
  scriptSpace: 85 / 2048,
  upperGap: 133 / 2048,
  upperRise: 500 / 2048,
  lowerGap: 133 / 2048,
  lowerDrop: 1240 / 2048,
  rule: 133 / 2048,
  topUp: 1200 / 2048,
  topUpDisplay: 1550 / 2048,
  bottomDown: 1030 / 2048,
  bottomDownDisplay: 1370 / 2048,
  fractionGap: 133 / 2048,
  fractionGapDisplay: 260 / 2048,
  stackUp: 940 / 2048,
  stackDown: 770 / 2048,
  barGap: 345 / 2048,
  rootGap: 345 / 2048,
  /** Between two rows of a matrix or array; measured. */
  rowGap: 662 / 2048,
  /** The line an equation makes is never less than Cambria's own. */
  strutUp: 1946 / 2048,
  strutDown: 455 / 2048,
};

/**
 * How much of its content a stretched bracket has to cover: this share, and
 * all but this much, ems. Both measured. The content counts twice as far as
 * it reaches from the axis, up or down.
 */
const FENCE_COVER = 0.835;
const FENCE_SHORT = 0.4;
/** Brackets around more than this keep clear of their neighbours, like a fraction. */
const FENCE_TALL = 1.5;

/** A narrow letter (f, t) stretched further than this looks bold; it is centred instead. */
const MAX_STRETCH = 1.25;

interface Glyph {
  width: number;
  height: number;
  depth: number;
  /** How far the letter leans past its width. */
  slant: number;
  corners?: Corners;
}

/** Heights and the distances that hold below each, then the one above them all. */
type Corner = { heights: number[]; distances: number[] };
type Side = 'topRight' | 'topLeft' | 'bottomRight' | 'bottomLeft';
type Corners = Partial<Record<Side, Corner>>;
const SIDES: Side[] = ['topRight', 'topLeft', 'bottomRight', 'bottomLeft'];

/** Each glyph as it is, as a script, and as a script of a script. */
let glyphs: Map<number, Glyph[]> | undefined;

function readGlyphs(): Map<number, Glyph[]> {
  const units = (value: string) => (parseInt(value, 36) || 0) / MATH_UNITS;
  const corners = new Map<string, Corners>();
  for (const entry of MATH_CORNERS.split(' ')) {
    const [key, ...sides] = entry.split(':');
    const read: Corners = {};
    sides.forEach((side, index) => {
      if (!side) return;
      const values = side.split(',').map(units);
      read[SIDES[index]] = { distances: values.filter((_, at) => at % 2 === 0), heights: values.filter((_, at) => at % 2 === 1) };
    });
    corners.set(key, read);
  }
  const out = new Map<number, Glyph[]>();
  for (const entry of MATH_GLYPHS.split(' ')) {
    const [code, ...rest] = entry.split(/:(.*)/);
    const cuts = rest[0].split(';');
    const forms: Glyph[] = [];
    for (let form = 0; form < 3; form++) {
      if (form > 0 && !cuts[form]) forms.push(forms[form - 1]);
      else {
        const [width, height = 0, depth = 0, slant = 0] = cuts[form].split(':').map(units);
        forms.push({ width, height, depth, slant, corners: corners.get(code + '.'.repeat(form)) });
      }
    }
    out.set(parseInt(code, 36), forms);
  }
  return out;
}

function glyphFor(code: number, level: Level = 1): Glyph | undefined {
  glyphs ??= readGlyphs();
  return glyphs.get(code)?.[Math.max(0, level - 1)];
}

/** The distance a glyph asks for at a corner, at a height from its baseline. */
function cornerAt(edge: Edge | undefined, side: Side, height: number): number {
  const corner = edge?.glyph.corners?.[side];
  if (!edge || !corner) return 0;
  const at = corner.heights.findIndex((limit) => height / edge.size < limit);
  return corner.distances[at < 0 ? corner.distances.length - 1 : at] * edge.size;
}

interface Size {
  width: number;
  height: number;
  depth: number;
}

const sizesOf = (sign: string): Size[] | undefined =>
  MATH_SIZES[sign]?.split(' ').map((entry) => {
    const [width, height, depth] = entry.split(':').map((value) => parseInt(value, 36) / MATH_UNITS);
    return { width, height, depth };
  });

/** Integral signs: how many strokes, and whether a ring crosses them. */
const INTEGRALS: Record<string, { strokes: number; ring: boolean }> = {
  '∫': { strokes: 1, ring: false },
  '∬': { strokes: 2, ring: false },
  '∭': { strokes: 3, ring: false },
  '∮': { strokes: 1, ring: true },
  '∯': { strokes: 2, ring: true },
  '∰': { strokes: 3, ring: true },
};
/** How far an integral's lower limit tucks back, text and display size. */
const INTEGRAL_SLANT = [415 / 2048, 755 / 2048];

/** Large operators whose glyph the bundled fonts hold only in small. */
const SMALL_TWIN: Record<string, string> = { '⋃': '∪', '⋂': '∩', '⋁': '∨', '⋀': '∧', '⨁': '⊕', '⨂': '⊗', '∐': '∏' };

/** What to draw for a character none of the fonts have. */
const STAND_IN: Record<string, string> = {
  '⋅': '·', '∙': '·', '∗': '*', '∣': '|', '∥': '‖', '⋯': '…', '≪': '«', '≫': '»', '≃': '≅', '∓': '±', '↦': '→',
  ȷ: 'j', ℓ: 'l', ℏ: 'h', ℝ: 'R', ℕ: 'N', ℤ: 'Z', ℚ: 'Q', ℂ: 'C', '″': '′′', '‴': '′′′', ϵ: 'ε', ϕ: 'φ', '∖': '\\', '∘': '°',
};

/* ==========================================================================
   Characters
   ========================================================================== */

/**
 * What a part is to its neighbours, which decides the space between them.
 * `text` is ordinary words, `block` a fraction or tall brackets, `operator` a
 * sum or a function with what it works on, `dots` an ellipsis; a `factorial`
 * closes like a bracket but keeps clear of what follows.
 */
type Kind = 'plain' | 'text' | 'binary' | 'relation' | 'comma' | 'open' | 'close' | 'factorial' | 'slash' | 'block' | 'operator' | 'dots' | 'space';

const BINARY = new Set('+−-±∓×÷∗*∘∙·⋅∩∪∧∨⊕⊗∖');
const RELATION = new Set('=<>≤≥≠≈≡∼≃≅≪≫∝∈∉∋⊂⊃⊆⊇⊥≺≻←→↔⇐⇒⇔↦');

function kindOf(character: string): Kind {
  if (/\s/.test(character)) return 'space';
  if (BINARY.has(character)) return 'binary';
  if (RELATION.has(character)) return 'relation';
  if (',;:.'.includes(character)) return 'comma';
  if (character === '!') return 'factorial';
  if (character === '/') return 'slash';
  if (character === '…' || character === '⋯') return 'dots';
  if ('([{⟨⌊⌈'.includes(character)) return 'open';
  if (')]}⟩⌋⌉'.includes(character)) return 'close';
  return 'plain';
}

/** Letters a math run slants: Latin and Greek. */
const LETTER = /^[A-Za-zıȷ\u0391-\u03c9\u03d1\u03d5\u03d6\u03f1\u03f5]$/;

/** The code point Cambria Math keeps an italic letter's own glyph under. */
function italicCode(character: string): number {
  const code = character.codePointAt(0)!;
  if (character === 'h') return 0x210e;
  if (character === 'ı') return 0x1d6a4;
  if (character === 'ȷ') return 0x1d6a5;
  if (code >= 0x41 && code <= 0x5a) return 0x1d434 + code - 0x41;
  if (code >= 0x61 && code <= 0x7a) return 0x1d44e + code - 0x61;
  if (code >= 0x391 && code <= 0x3a9) return 0x1d6e2 + code - 0x391;
  if (code >= 0x3b1 && code <= 0x3c9) return 0x1d6fc + code - 0x3b1;
  return code;
}

/**
 * What a character of a math run is drawn as: a hyphen is a minus, an
 * apostrophe a prime, and a ready-made "mathematical" letter the plain
 * letter in its style.
 */
function normalise(character: string, letters: Letters): { character: string; letters: Letters } {
  const code = character.codePointAt(0)!;
  if (character === '-') return { character: '−', letters };
  if (character === "'") return { character: '′', letters };
  if ((code >= 0x1d400 && code <= 0x1d7ff) || code === 0x210e) {
    const plain = character.normalize('NFKC');
    const bold = code < 0x1d434 || (code >= 0x1d6a8 && code < 0x1d6e2) || code >= 0x1d7ce;
    const both = code >= 0x1d468 && code < 0x1d49c;
    return { character: plain, letters: both ? 'boldItalic' : bold ? 'bold' : 'italic' };
  }
  return { character, letters };
}

/* ==========================================================================
   Setting
   ========================================================================== */

export interface MathContext {
  face: (props: RunProps) => Face;
  /** Draws the signs the serif font does not have. */
  symbols?: () => Face;
}

/** 0 display, 1 in a line of text, 2 script, 3 script of a script. */
type Level = 0 | 1 | 2 | 3;

interface Style {
  /** Size of the surrounding text, points. */
  size: number;
  level: Level;
  /** Inside an equation of its own: fractions in fractions keep their size. */
  roomy: boolean;
  /** Inside something that has an accent over it. */
  accented?: boolean;
}

type Draw = (x: number, baseline: number, out: DrawOp[]) => void;

interface Box {
  width: number;
  /** Ink above and below the baseline. */
  height: number;
  depth: number;
  /** How far its last letter leans past its width. */
  slant: number;
  /** Its first and last glyph, for the scripts that fit around them. */
  first?: Edge;
  last?: Edge;
  /** A fraction, or brackets grown tall: it keeps clear of its neighbours. */
  tall?: boolean;
  draw: Draw;
}

interface Edge {
  glyph: Glyph;
  size: number;
}

interface Atom extends Box {
  kind: Kind;
  /** A lone character: scripts sit at their standard shifts. */
  simple: boolean;
  /** Adjacent text of the same look is drawn as one string. */
  text?: { text: string; face: Face; size: number; color: string; rise: number; inset: number };
}

/** Text drawn at a level: Word rounds script sizes down to half points. */
function sizeAt(size: number, level: Level): number {
  if (level < 2) return size;
  return Math.max(1, Math.floor(size * (level === 2 ? 0.73 : 0.6) * 2 + 1e-6) / 2);
}

const smaller = (level: Level): Level => (level < 2 ? 2 : 3);
/** 'auto' is settled where the equation meets its paragraph. */
const colorOf = (props: RunProps) => props.color ?? 'auto';
const EMPTY: Box = { width: 0, height: 0, depth: 0, slant: 0, draw: () => {} };

const f = (value: number) => value.toFixed(3);

/** A filled bar; `y` is its top, downwards from the baseline. */
const bar = (x: number, y: number, w: number, h: number, props: RunProps): Draw => (ox, oy, out) =>
  out.push({ kind: 'rect', x: ox + x, y: oy + y, w, h, fill: colorOf(props) });

type Point = [number, number];

/** A filled outline from path commands, relative to the baseline's start. */
const shape = (commands: [string, ...Point[]][], props: RunProps): Draw => (ox, oy, out) =>
  out.push({
    kind: 'path',
    d: commands.map(([command, ...points]) => command + points.map(([x, y]) => `${f(ox + x)},${f(oy + y)}`).join(' ')).join(' '),
    fill: colorOf(props),
  });

const together = (...parts: [Box | Draw, number, number][]): Draw => (x, y, out) => {
  for (const [part, dx, dy] of parts) (typeof part === 'function' ? part : part.draw)(x + dx, y + dy, out);
};

class MathSetter {
  private readonly context: MathContext;

  constructor(context: MathContext) {
    this.context = context;
  }

  /* ------------------------------------------------------- characters */

  private character(raw: string, asked: Letters, props: RunProps, style: Style): Atom {
    const { character: plain, letters } = normalise(raw, asked);
    // Under an accent i and j lose their dot.
    const dotless = style.accented && (plain === 'i' ? 'ı' : plain === 'j' ? 'ȷ' : undefined);
    const character = dotless || plain;
    const size = sizeAt(props.size ?? style.size, style.level);
    const slanted = LETTER.test(character) && (letters === 'italic' || letters === 'boldItalic');
    const bold = letters === 'bold' || letters === 'boldItalic';
    const kind = kindOf(character);
    const known = glyphFor(slanted ? italicCode(character) : character.codePointAt(0)!, style.level);
    const { text, face } = this.drawable(character, this.context.face(faceProps(slanted ? (bold ? 'boldItalic' : 'italic') : bold ? 'bold' : 'upright')));
    const width = (known?.width ?? face.width(text, 1)) * size;
    const natural = face.drawnWidth(text, size);
    // Scripts are cut wider: only what the letter itself is stretched counts.
    const wider = known && style.level > 1 ? known.width / (glyphFor(slanted ? italicCode(character) : character.codePointAt(0)!)?.width || known.width) : 1;
    const inset = kind === 'plain' && width > natural * MAX_STRETCH * wider ? (width - natural) / 2 : 0;
    const measured = known ?? { width: face.width(text, 1), height: 0.7, depth: 0.2, slant: 0 };
    const edge = { glyph: measured, size };
    return {
      kind,
      simple: true,
      width,
      height: kind === 'space' ? 0 : measured.height * size,
      depth: kind === 'space' ? 0 : measured.depth * size,
      slant: measured.slant * size,
      first: edge,
      last: edge,
      draw: () => {},
      // Dots standing in for centred ones are lifted to the axis.
      text: kind === 'space' ? undefined : { text, face, size, color: colorOf(props), rise: character === '⋯' ? K.axis * size : 0, inset },
    };
  }

  /** A character as one of the fonts can draw it. */
  private drawable(character: string, face: Face): { text: string; face: Face } {
    if (face.has(character.codePointAt(0)!)) return { text: character, face };
    const symbols = this.context.symbols?.();
    if (symbols?.has(character.codePointAt(0)!)) return { text: character, face: symbols };
    const other = STAND_IN[character];
    if (other && face.has(other.codePointAt(0)!)) return { text: other, face };
    if (other && symbols?.has(other.codePointAt(0)!)) return { text: other, face: symbols };
    return { text: '?', face };
  }

  /** Ordinary text: its own font and spaces, nothing slanted or replaced. */
  private words(text: string, props: RunProps, style: Style): Atom {
    const resolved = textProps(props);
    const face = this.context.face(resolved);
    const size = sizeAt(props.size ?? style.size, style.level);
    let shown = '';
    let width = 0;
    for (const character of text) {
      shown += face.shows(character.codePointAt(0)!) ? character : this.drawable(character, face).text;
      width += (resolved.font === 'Cambria Math' && !resolved.bold && !resolved.italic ? glyphFor(character.codePointAt(0)!)?.width : undefined) ?? face.width(character, 1);
    }
    width *= size;
    return {
      kind: 'text',
      simple: false,
      width,
      height: 0.7 * size,
      depth: 0.2 * size,
      slant: 0,
      draw: (x, y, out) => {
        if (shown.trim()) out.push({ kind: 'text', x, y, text: shown, face, size, color: colorOf(props), width });
      },
    };
  }

  /* ------------------------------------------------------------- rows */

  atoms(nodes: MathNode[], style: Style): Atom[] {
    const out: Atom[] = [];
    for (const node of nodes) {
      if (node.k === 'run') {
        if (node.letters === 'text') out.push(this.words(node.text, node.props, style));
        // Invisible operators ("function application") have nothing to show.
        else for (const character of node.text.replace(/[\u2061-\u2064\u200b-\u200d\ufeff]/g, '')) out.push(this.character(character, node.letters, node.props, style));
      } else if (node.k !== 'break') out.push(this.compound(node, style));
    }
    // A comma or point before a digit belongs to a number, 0,5 or ,5, unless
    // it ends something else: x,5 is a list.
    const at = (index: number) => out[index]?.text?.text ?? '';
    out.forEach((atom, index) => {
      if (!/^[,.]$/.test(at(index)) || !/^\d$/.test(at(index + 1))) return;
      const before = out[index - 1];
      if (before && ((before.text || before.kind === 'space') && !LETTER.test(at(index - 1)) && !/^[%!]$/.test(at(index - 1)))) atom.kind = 'plain';
    });
    // One space typed behind a comma is the space the comma keeps anyway;
    // with more of them, those spaces are all there is.
    out.forEach((atom, index) => {
      if (atom.kind !== 'comma' || !/^[,.]$/.test(at(index))) return;
      let next = index + 1;
      while (out[next]?.kind === 'space') next++;
      const typed = next - index - 1;
      if (typed > (at(index) === '.' ? 1 : 2)) atom.kind = 'plain';
      else if (typed === 1 && out[next] && out[next].kind !== 'text') out[index + 1].width = 0;
    });
    // A sign with nothing to its left to work on is not an operation: the
    // minus of −a stands close to its a. A | opens where an operand is due.
    let before: Kind | null = null;
    out.forEach((atom, index) => {
      if (atom.kind === 'space') return;
      const due = before === null || ['binary', 'relation', 'open', 'comma', 'slash'].includes(before);
      const next = out.slice(index + 1).find((other) => other.kind !== 'space')?.kind;
      if (atom.kind === 'binary' && /^[+−±∓]$/.test(at(index)) && (due || next === 'close' || next === 'comma')) atom.kind = 'plain';
      if (at(index) === '|') atom.kind = due ? 'open' : 'plain';
      before = atom.kind;
    });
    return out;
  }

  /** Space between two neighbours, points. Scripts are set tight, but for sums and functions. */
  private gap(left: Atom, right: Atom, style: Style): number {
    const thin = sizeAt(style.size, style.level) / 6;
    const [a, b] = [left.kind, right.kind];
    if (style.level > 1) return b === 'operator' && !['open', 'relation', 'comma'].includes(a) ? thin : 0;
    const large = (kind: Kind) => kind === 'block' || kind === 'operator';
    if (a === 'open') return 0;
    if (b === 'close') return a === 'comma' || a === 'dots' ? thin : 0;
    if (a === 'slash') return large(b) || b === 'dots' ? thin : 0;
    if (b === 'slash') return large(a) ? thin : 0;
    if (a === 'comma') return b === 'binary' || (b === 'text' && left.text?.text !== ';') ? 0 : thin;
    if (a === 'relation' || b === 'relation') return a === b || b === 'comma' || a === 'binary' || b === 'binary' ? 0 : (thin * 5) / 3;
    if (a === 'binary' || b === 'binary') return a === b || b === 'comma' ? 0 : a === 'dots' ? thin : (thin * 4) / 3;
    if (large(a) || large(b) || a === 'dots' || b === 'dots') return thin;
    return a === 'factorial' && b !== 'comma' && b !== 'factorial' ? thin : 0;
  }

  /** The same for one of a row: typed spaces come on top of what their neighbours keep. */
  private gapBefore(atoms: Atom[], index: number, style: Style): number {
    if (index === 0 || atoms[index].kind === 'space') return 0;
    let left = index - 1;
    while (left > 0 && atoms[left].kind === 'space') left--;
    // A colon keeps no space of its own where one is typed.
    if (left < index - 1 && atoms[left].text?.text === ':') return 0;
    return this.gap(atoms[left], atoms[index], style);
  }

  /** A slanting letter keeps clear of what follows, unless that is a letter or digit too. */
  private lean(left: Atom, right: Atom): number {
    if (left.kind === 'operator') return left.slant;
    return left.text && right.kind !== 'text' && !(right.text && right.kind === 'plain' && !/^[|,.]$/.test(right.text.text)) ? left.slant : 0;
  }

  pack(atoms: Atom[], style: Style): Box {
    if (atoms.length === 0) return EMPTY;
    const at: number[] = [];
    let x = 0;
    let height = 0;
    let depth = 0;
    atoms.forEach((atom, index) => {
      if (index > 0) x += this.gapBefore(atoms, index, style) + this.lean(atoms[index - 1], atom);
      at.push(x);
      x += atom.width;
      height = Math.max(height, atom.height);
      depth = Math.max(depth, atom.depth);
    });
    const last = atoms[atoms.length - 1];
    return {
      width: x,
      height,
      depth,
      slant: last.slant,
      first: atoms[0].first,
      last: last.last,
      draw: (ox, oy, out) => {
        for (let index = 0; index < atoms.length; index++) {
          const atom = atoms[index];
          if (!atom.text) {
            atom.draw(ox + at[index], oy, out);
            continue;
          }
          // Letters and digits that touch go out as one string, so a name
          // like MAE is found when the PDF is searched.
          let { text } = atom.text;
          let end = index;
          while (atom.text.inset === 0 && /^[\p{L}\p{N}]/u.test(text) && end + 1 < atoms.length) {
            const next = atoms[end + 1];
            if (!next.text || next.text.inset > 0 || !/^[\p{L}\p{N}]/u.test(next.text.text) || at[end + 1] - at[end] - atoms[end].width > 0.01) break;
            if (next.text.face !== atom.text.face || next.text.size !== atom.text.size || next.text.color !== atom.text.color) break;
            text += next.text.text;
            end++;
          }
          const { face, size, color, rise, inset } = atom.text;
          const wide = at[end] + atoms[end].width - at[index];
          out.push({ kind: 'text', x: ox + at[index] + inset, y: oy - rise, text, face, size, color, width: wide - 2 * inset });
          index = end;
        }
      },
    };
  }

  row(nodes: MathNode[], style: Style): Box {
    return this.pack(this.atoms(nodes, style), style);
  }

  /* ------------------------------------------------------- structures */

  private compound(node: Exclude<MathNode, { k: 'run' | 'break' }>, style: Style): Atom {
    const box = this.build(node, style);
    const operator = node.k === 'nary' || node.k === 'function';
    return { ...box, kind: operator ? 'operator' : box.tall ? 'block' : 'plain', simple: false };
  }

  private build(node: Exclude<MathNode, { k: 'run' | 'break' }>, style: Style): Box {
    const em = sizeAt(style.size, style.level);
    switch (node.k) {
      case 'script':
        return this.script(node, style, em);
      case 'fraction':
        return this.fraction(node, style, em);
      case 'nary':
        return this.nary(node, style, em);
      case 'fence':
        return this.fence(node, style, em);
      case 'grid':
        return this.grid(node, style, em);
      case 'root':
        return this.root(node, style, em);
      case 'accent':
        return this.accent(node, style, em);

      case 'rule': {
        const body = this.row(node.body, style);
        const thick = K.rule * em;
        const reach = (node.above ? body.height : body.depth) + K.barGap * em;
        const line = bar(0, node.above ? -reach - thick : reach, body.width + body.slant, thick, node.props);
        return {
          ...body,
          width: body.width + body.slant,
          height: node.above ? reach + 2 * thick : body.height,
          depth: node.above ? body.depth : reach + 2 * thick,
          slant: 0,
          draw: together([body, 0, 0], [line, 0, 0]),
        };
      }

      case 'limit': {
        const body = this.row(node.body, style);
        const limit = this.row(node.limit, { ...style, level: smaller(style.level) });
        return this.stack(body, node.above ? undefined : limit, node.above ? limit : undefined, em, 0);
      }

      case 'function': {
        return this.applied(this.row(node.name, style), node.body, style);
      }

      case 'brace': {
        const body = this.row(node.body, style);
        const tall = 0.3 * em;
        const edge = 0.12 * em;
        const width = Math.max(body.width, 0.8 * em);
        const dx = (width - body.width) / 2;
        const from = node.above ? -body.height - edge : body.depth + edge;
        const mark = this.lying(node.mark, width, tall, node.above ? -1 : 1, em, node.props);
        return {
          width,
          height: node.above ? body.height + edge + tall : body.height,
          depth: node.above ? body.depth : body.depth + edge + tall,
          slant: 0,
          draw: together([body, dx, 0], [mark, 0, from]),
        };
      }

      case 'frame': {
        const body = this.row(node.body, style);
        const pad = 0.17 * em;
        const side = 0.24 * em;
        const thick = 0.06 * em;
        const width = body.width + 2 * side;
        const height = body.height + pad + thick;
        const depth = body.depth + pad + thick;
        const lines: [Draw, number, number][] = [];
        const add = (shown: boolean, line: Draw) => shown && lines.push([line, 0, 0]);
        add(node.sides.top, bar(0, -height, width, thick, node.props));
        add(node.sides.bottom, bar(0, depth - thick, width, thick, node.props));
        add(node.sides.left, bar(0, -height, thick, height + depth, node.props));
        add(node.sides.right, bar(width - thick, -height, thick, height + depth, node.props));
        return { width, height, depth, slant: 0, draw: together([body, side, 0], ...lines) };
      }

      case 'phantom': {
        const body = this.row(node.body, style);
        return node.shown ? body : { ...body, draw: () => {} };
      }
    }
  }

  /** What a sum or a function works on: a thin space away, unless a bracket opens it. */
  private applied(head: Box, nodes: MathNode[], style: Style): Box {
    const atoms = this.atoms(nodes, style);
    let first: MathNode | undefined = nodes[0];
    while (first?.k === 'script') first = first.base[0];
    const opens = first?.k === 'fence' || (first?.k === 'run' && kindOf(first.text.charAt(0)) === 'open');
    return this.beside(head, opens ? 0 : sizeAt(style.size, style.level) / 6, this.pack(atoms, style));
  }

  private beside(left: Box, gap: number, right: Box): Box {
    return {
      width: left.width + gap + right.width,
      height: Math.max(left.height, right.height),
      depth: Math.max(left.depth, right.depth),
      slant: right.slant,
      first: left.first,
      last: right.last,
      draw: together([left, 0, 0], [right, left.width + gap, 0]),
    };
  }

  private script(node: Extract<MathNode, { k: 'script' }>, style: Style, em: number): Box {
    const inner = { ...style, level: smaller(style.level) };
    const atoms = this.atoms(node.base, style);
    const base = this.pack(atoms, style);
    const sub = node.sub && this.row(node.sub, inner);
    // A prime is made to stand at the top of a letter as it is.
    const prime = node.sup?.every((part) => part.k === 'run' && /^['′″‴]+$/.test(part.text)) ?? false;
    const sup = node.sup && this.row(node.sup, prime ? style : inner);
    const { up, down } = prime ? { ...this.shifts(base, true, sub, undefined, em), up: 0 } : this.shifts(base, atoms.every((atom) => atom.simple), sub, sup, em);
    const after = K.scriptSpace * em;
    const height = Math.max(base.height, sup ? up + sup.height : 0);
    const depth = Math.max(base.depth, sub ? down + sub.depth : 0);

    if (node.before) {
      const wide = Math.max(sub?.width ?? 0, sup?.width ?? 0);
      return {
        ...base,
        width: wide + after + base.width,
        height,
        depth,
      tall: atoms[atoms.length - 1]?.kind === 'block',
        draw: together([sub ?? EMPTY, wide - (sub?.width ?? 0), down], [sup ?? EMPTY, wide - (sup?.width ?? 0), -up], [base, wide + after, 0]),
      };
    }
    // Scripts move in under and over a slanting letter as its corners allow.
    const under = sub ? this.corner(base, sub, 'bottom', down) : 0;
    const over = sup ? base.slant + (prime ? 0 : this.corner(base, sup, 'top', up)) : 0;
    const width = Math.max(base.width, sub ? base.width + under + sub.width + sub.slant : 0, sup ? base.width + over + sup.width + sup.slant : 0) + after;
    return {
      width,
      height,
      depth,
      tall: atoms[atoms.length - 1]?.kind === 'block',
      slant: 0,
      draw: together([base, 0, 0], [sub ?? EMPTY, base.width + under, down], [sup ?? EMPTY, base.width + over, -up]),
    };
  }

  /**
   * The distance between a letter and its script. Both say how near the other
   * may come at each height; it is asked where the script ends and where the
   * letter does, and the wider answer holds.
   */
  private corner(base: Box, script: Box, at: 'top' | 'bottom', shift: number): number {
    const [right, left]: [Side, Side] = at === 'top' ? ['topRight', 'bottomLeft'] : ['bottomRight', 'topLeft'];
    const raised = at === 'top' ? shift : -shift;
    const { last } = base;
    const { first } = script;
    const ends = at === 'top' ? [raised - script.depth, (last?.glyph.height ?? 0) * (last?.size ?? 0)] : [raised + script.height, -(last?.glyph.depth ?? 0) * (last?.size ?? 0)];
    return Math.max(...ends.map((height) => cornerAt(last, right, height) + cornerAt(first, left, height - raised)));
  }

  /** How far scripts are raised and lowered beside what carries them. */
  private shifts(base: Box, simple: boolean, sub: Box | undefined, sup: Box | undefined, em: number): { up: number; down: number } {
    let up = K.supUp * em;
    let down = K.subDown * em;
    if (!simple) {
      up = Math.max(up, base.height - K.supDrop * em);
      down = Math.max(down, base.depth + K.subDrop * em);
    }
    if (sub && sup) {
      // Both: pushed apart until a clear gap is left between them.
      const missing = K.scriptGap * em - (up - sup.depth - (sub.height - down));
      if (missing > 0) {
        up += missing / 2;
        down += missing / 2;
      }
    }
    return { up, down };
  }

  /** Limits over and under. `slant` leans them the way an integral leans. */
  private stack(body: Box, under: Box | undefined, over: Box | undefined, em: number, slant: number): Box {
    const width = Math.max(body.width, under?.width ?? 0, over?.width ?? 0);
    const centre = width / 2;
    const up = over ? body.height + Math.max(K.upperRise * em, K.upperGap * em + over.depth) : 0;
    const down = under ? body.depth + Math.max(K.lowerDrop * em, K.lowerGap * em + under.height) : 0;
    return {
      width,
      height: over ? up + over.height : body.height,
      depth: under ? down + under.depth : body.depth,
      slant: 0,
      draw: together(
        [body, centre - body.width / 2, 0],
        [under ?? EMPTY, centre - (under?.width ?? 0) / 2 - slant / 2, down],
        [over ?? EMPTY, centre - (over?.width ?? 0) / 2 + slant / 2, -up],
      ),
    };
  }

  private fraction(node: Extract<MathNode, { k: 'fraction' }>, style: Style, em: number): Box {
    if (node.type === 'lin' || node.type === 'skw') {
      const top = this.row(node.top, style);
      const bottom = this.row(node.bottom, style);
      const slash = this.pack([this.character('/', 'upright', node.props, style)], style);
      const [up, down] = node.type === 'skw' ? [0.33 * em, 0.44 * em] : [0, 0];
      const x1 = top.width - (node.type === 'skw' ? 0.05 * em : 0);
      const x2 = x1 + slash.width - (node.type === 'skw' ? 0.03 * em : 0);
      return {
        width: x2 + bottom.width,
        height: Math.max(slash.height, up + top.height),
        depth: Math.max(slash.depth, down + bottom.depth),
        slant: 0,
        draw: together([top, 0, -up], [slash, x1, down / 4], [bottom, x2, down]),
      };
    }

    const display = style.level === 0;
    const inner = { ...style, level: display ? (1 as Level) : style.roomy ? style.level : smaller(style.level) };
    const top = this.row(node.top, inner);
    const bottom = this.row(node.bottom, inner);
    const barred = node.type === 'bar';
    const half = (K.rule * em) / 2;
    const axis = K.axis * em;
    const gap = (display ? K.fractionGapDisplay : K.fractionGap) * em;
    let up = (display ? K.topUpDisplay : barred ? K.topUp : K.stackUp) * em;
    let down = (display ? K.bottomDownDisplay : barred ? K.bottomDown : K.stackDown) * em;
    up = Math.max(up, axis + half + gap + top.depth);
    down = Math.max(down, bottom.height + gap + half - axis);
    const topWidth = top.width + top.slant;
    const bottomWidth = bottom.width + bottom.slant;
    // The rule of a fraction reaches past that of a fraction inside it.
    const nested = [node.top, node.bottom].some((part) => part.length === 1 && part[0].k === 'fraction');
    const width = Math.max(topWidth, bottomWidth) + (nested ? 0.2 * style.size : 0);
    return {
      width,
      height: up + top.height,
      depth: down + bottom.depth,
      slant: 0,
      tall: true,
      draw: together(
        [top, (width - topWidth) / 2, -up],
        [barred ? bar(0, -axis - half, width, 2 * half, node.props) : EMPTY, 0, 0],
        [bottom, (width - bottomWidth) / 2, down],
      ),
    };
  }

  /* ---------------------------------------------------- big operators */

  private nary(node: Extract<MathNode, { k: 'nary' }>, style: Style, em: number): Box {
    const display = style.level === 0;
    const integral = INTEGRALS[node.sign];
    const sign = this.sign(node.sign, display, node.props, em);
    const inner = { ...style, level: smaller(style.level) };
    const sub = node.sub && this.row(node.sub, inner);
    const sup = node.sup && this.row(node.sup, inner);
    const slant = integral ? INTEGRAL_SLANT[display ? 1 : 0] * em : 0;

    let head: Box;
    if (node.stacked && display) head = this.stack(sign, sub, sup, em, slant);
    else {
      // A small sum carries its limits like a letter does.
      const { up, down } = !display && integral ? { up: 0.61 * em, down: 0.41 * em } : this.shifts(sign, !display, sub, sup, em);
      head = {
        width: Math.max(sign.width, sub ? sign.width - slant + sub.width + sub.slant : 0, sup ? sign.width + sup.width + sup.slant : 0),
        height: Math.max(sign.height, sup ? up + sup.height : 0),
        depth: Math.max(sign.depth, sub ? down + sub.depth : 0),
        slant: 0,
        draw: together([sign, 0, 0], [sub ?? EMPTY, sign.width - slant, down], [sup ?? EMPTY, sign.width, -up]),
      };
    }
    return this.applied(head, node.body, style);
  }

  private sign(character: string, display: boolean, props: RunProps, em: number): Box {
    const integral = INTEGRALS[character];
    const single = integral ? '∫' : character;
    const sizes = sizesOf(single) ?? sizesOf('∏')!;
    const size = sizes[display ? 2 : 0];
    const { text, face } = this.drawable(SMALL_TWIN[single] ?? single, this.context.face(faceProps('upright')));
    const ink = face.extent(text.codePointAt(0)!);
    const height = size.height * em;
    const depth = size.depth * em;
    const scale = (height + depth) / Math.max(0.1, ink.top - ink.bottom);
    // An integral keeps its own proportions; a sum is fitted to its width.
    const natural = face.drawnWidth(text, scale);
    const drawn = integral ? Math.min(natural, size.width * em) : size.width * em;
    const inset = (size.width * em - drawn) / 2;
    const step = size.width * em * 0.55;
    const strokes = integral?.strokes ?? 1;
    const width = size.width * em + step * (strokes - 1);
    return {
      width,
      height,
      depth,
      slant: 0,
      draw: (x, y, out) => {
        for (let index = 0; index < strokes; index++) {
          out.push({ kind: 'text', x: x + step * index + inset, y: y + depth + ink.bottom * scale, text, face, size: scale, color: colorOf(props), width: drawn });
        }
        if (!integral?.ring) return;
        const rx = width * 0.3;
        const ry = 0.2 * em;
        const cx = x + width / 2;
        const cy = y - K.axis * em;
        const k = 0.5523;
        out.push({
          kind: 'path',
          d: `M${f(cx - rx)},${f(cy)} C${f(cx - rx)},${f(cy - ry * k)} ${f(cx - rx * k)},${f(cy - ry)} ${f(cx)},${f(cy - ry)} C${f(cx + rx * k)},${f(cy - ry)} ${f(cx + rx)},${f(cy - ry * k)} ${f(cx + rx)},${f(cy)} C${f(cx + rx)},${f(cy + ry * k)} ${f(cx + rx * k)},${f(cy + ry)} ${f(cx)},${f(cy + ry)} C${f(cx - rx * k)},${f(cy + ry)} ${f(cx - rx)},${f(cy + ry * k)} ${f(cx - rx)},${f(cy)} Z`,
          stroke: colorOf(props),
          strokeWidth: 0.045 * em,
        });
      },
    };
  }

  /* --------------------------------------------------------- brackets */

  private fence(node: Extract<MathNode, { k: 'fence' }>, style: Style, em: number): Box {
    const parts = node.parts.map((part) => this.row(part, style));
    const height = Math.max(0, ...parts.map((part) => part.height));
    const depth = Math.max(0, ...parts.map((part) => part.depth));
    const axis = K.axis * em;
    const reach = node.grow ? 2 * Math.max(height - axis, depth + axis) : 0;
    // Brackets in brackets of the same kind: the outer ones are a size larger.
    const nested = node.grow && node.parts.some((part) => part.some((inner) => inner.k === 'fence' && inner.open === node.open && inner.close === node.close));
    const bracket = (character: string) => this.bracket(character, reach, nested ? 1 : 0, node.props, style, em);

    const boxes: Box[] = [bracket(node.open)];
    parts.forEach((part, index) => {
      if (index > 0) boxes.push(bracket(node.between));
      boxes.push(part);
    });
    boxes.push(bracket(node.close));
    const box = boxes.reduce((left, right) => this.beside(left, left.slant, right));
    return { ...box, slant: 0, tall: boxes[0].tall || boxes[boxes.length - 1].tall };
  }

  private bracket(character: string, reach: number, least: number, props: RunProps, style: Style, em: number): Box {
    if (!character) return EMPTY;
    const twin = { ')': '(', ']': '[', '}': '{', '⟩': '⟨', '⌋': '⌊', '⌉': '⌊', '⌈': '⌊', '∥': '‖' }[character] ?? character;
    const sizes = sizesOf(twin);
    const need = Math.max(FENCE_COVER * reach, reach - FENCE_SHORT * em);
    const tallest = sizes?.[sizes.length - 1];
    const chosen = sizes?.find((size, index) => index >= least && (size.height + size.depth) * em >= need) ?? { ...(tallest ?? { width: 0 }), height: need / em / 2, depth: need / em / 2 };
    if (!sizes || (chosen === sizes[0] && !/[⟨⌊‖]/.test(twin))) return this.pack([this.character(character, 'upright', props, style)], style);

    const tall = (chosen.height + chosen.depth) * em;
    const width = chosen.width * em;
    const top = -K.axis * em - tall / 2;
    return {
      width,
      height: -top,
      depth: tall + top,
      slant: 0,
      tall: reach > FENCE_TALL * em,
      draw: shape(outline(character, width, top, tall, em), props),
    };
  }

  /** A brace, bracket, or arrow lying over or under something. */
  private lying(mark: string, width: number, tall: number, away: 1 | -1, em: number, props: RunProps): Draw {
    const thick = 0.055 * em;
    if ('→←↔⇒⇐⇔\u20d7'.includes(mark)) {
      const y = away * tall * 0.6;
      const wing = 0.13 * em;
      const parts: [Draw, number, number][] = [[bar(thick, y - thick / 2, width - 2 * thick, thick, props), 0, 0]];
      if ('→↔⇒⇔\u20d7'.includes(mark)) parts.push([shape([['M', [width, y]], ['L', [width - 2 * wing, y - wing]], ['L', [width - 1.4 * wing, y]], ['L', [width - 2 * wing, y + wing]], ['Z']], props), 0, 0]);
      if ('←↔⇐⇔'.includes(mark)) parts.push([shape([['M', [0, y]], ['L', [2 * wing, y - wing]], ['L', [1.4 * wing, y]], ['L', [2 * wing, y + wing]], ['Z']], props), 0, 0]);
      return together(...parts);
    }
    // The brace of a stretched {, turned on its side.
    const side = '⏠⎴⏜'.includes(mark) ? '(' : mark === '⎵' || mark === '⏝' ? '(' : '{';
    const upright = outline(side, tall, 0, width, em);
    return shape(
      upright.map(([command, ...points]) => [command, ...points.map(([x, y]): Point => [y, away * (tall - x)])]),
      props,
    );
  }

  /* ------------------------------------------------- matrices, arrays */

  private grid(node: Extract<MathNode, { k: 'grid' }>, style: Style, em: number): Box {
    const rows = node.rows.map((row) => {
      if (!node.equations) return row.map((cell) => this.row(cell, style));
      // A row of an array is one equation: signs at its & marks keep their space.
      const atoms = this.atoms(row.flat(), style);
      let from = 0;
      return row.map((cell) => {
        const to = from + this.atoms(cell, style).length;
        const box = this.pack(atoms.slice(from, to), style);
        const lead = from > 0 && from < to ? this.gapBefore(atoms, from, style) + this.lean(atoms[from - 1], atoms[from]) : 0;
        from = to;
        return lead > 0 ? { ...box, width: box.width + lead, draw: together([box, lead, 0]) } : box;
      });
    });
    const widths: number[] = [];
    for (const row of rows) row.forEach((cell, index) => (widths[index] = Math.max(widths[index] ?? 0, cell.width + cell.slant)));
    // Equations line up at their & marks: right of one, left of the next.
    const aligned = node.equations && widths.length > 1;
    const space = node.equations ? 0 : em;

    const placed: [Box, number, number][] = [];
    const heights = rows.map((row) => Math.max(0, ...row.map((cell) => cell.height)));
    const depths = rows.map((row) => Math.max(0, ...row.map((cell) => cell.depth)));
    let y = 0;
    rows.forEach((row, index) => {
      // Rows stand a line apart, or further where what they hold needs it.
      if (index > 0) y += Math.max((K.strutUp + K.strutDown) * em, depths[index - 1] + K.rowGap * em + heights[index]);
      let x = 0;
      row.forEach((cell, column) => {
        const side = aligned ? (column % 2 === 0 ? 'right' : 'left') : (node.align[column] ?? 'center');
        const slack = widths[column] - cell.width;
        placed.push([cell, x + (side === 'right' ? slack : side === 'left' ? 0 : slack / 2), y]);
        x += widths[column] + space;
      });
    });
    const width = widths.reduce((sum, value) => sum + value, 0) + space * Math.max(0, widths.length - 1);
    // What the rows show, top to bottom, is centred on the axis.
    const half = (heights[0] + y + depths[depths.length - 1]) / 2;
    const top = half + K.axis * em - heights[0];
    const box: Box = { width, height: half + K.axis * em, depth: Math.max(0, half - K.axis * em), slant: 0, draw: (ox, oy, out) => placed.forEach(([cell, x, dy]) => cell.draw(ox + x, oy - top + dy, out)) };
    const tag = node.tags.find((entry) => entry);
    return tag ? this.beside(box, 2 * em, this.row(tag, style)) : box;
  }

  /* --------------------------------------------------- roots, accents */

  private root(node: Extract<MathNode, { k: 'root' }>, style: Style, em: number): Box {
    const body = this.row(node.body, style);
    const thick = K.rule * em;
    const need = body.height + body.depth + K.rootGap * em + thick;
    const sizes = sizesOf('√')!;
    const chosen = sizes.find((size) => (size.height + size.depth) * em >= need) ?? { ...sizes[sizes.length - 1], height: need / em, depth: 0 };
    const tall = Math.max(need, (chosen.height + chosen.depth) * em);
    const top = -(body.height + K.rootGap * em + thick + (tall - need) / 2);
    const wide = chosen.width * em;
    const width = body.width + body.slant;

    const degree = node.degree && this.row(node.degree, { ...style, level: 3 });
    const x = degree ? Math.max(0, K.rule * em + degree.width - (640 / 2048) * em) : 0;
    const bottom = top + tall;
    const knee = Math.max(top + tall * 0.45, bottom - 0.45 * em);
    const thin = 0.032 * em;
    const stem = 0.08 * em;
    const sign = shape(
      [
        ['M', [0.06 * em, knee + 0.09 * em]],
        ['L', [0.2 * em, knee]],
        ['L', [wide * 0.55, bottom - 0.17 * em]],
        ['L', [wide - thin, top]],
        ['L', [wide + width, top]],
        ['L', [wide + width, top + thick]],
        ['L', [wide + thin * 0.6, top + thick]],
        ['L', [wide * 0.55 + thin, bottom]],
        ['L', [wide * 0.55 - thin, bottom]],
        ['L', [0.2 * em - stem * 0.45, knee + 0.075 * em]],
        ['L', [0.075 * em, knee + 0.12 * em]],
        ['Z'],
      ],
      node.props,
    );
    const lift = 0.65 * tall - bottom + (degree?.depth ?? 0);
    return {
      width: x + wide + width,
      height: Math.max(-top + thick, degree ? lift + degree.height : 0),
      depth: Math.max(body.depth, bottom),
      slant: 0,
      draw: together([degree ?? EMPTY, 0, -lift], [sign, x, 0], [body, x + wide, 0]),
    };
  }

  private accent(node: Extract<MathNode, { k: 'accent' }>, style: Style, em: number): Box {
    if (!node.mark) return this.row(node.body, style);
    const atoms = this.atoms(node.body, { ...style, accented: true });
    const body = this.pack(atoms, style);
    // An accented fraction still keeps clear of its neighbours.
    const tall = atoms.length === 1 && atoms[0].kind === 'block';
    const box = { ...body, width: body.width + body.slant, slant: 0, height: body.height + 0.24 * em, tall };
    if ('\u0304\u0305¯‾'.includes(node.mark)) {
      return { ...box, draw: together([body, 0, 0], [bar(body.slant, -body.height - 0.16 * em, body.width, K.rule * em, node.props), 0, 0]) };
    }
    if ('\u20d6\u20d7\u20e1→←'.includes(node.mark)) {
      const arrow = this.lying(node.mark === '\u20d6' || node.mark === '←' ? '←' : node.mark === '\u20e1' ? '↔' : '→', Math.max(body.width, 0.45 * em), 0.2 * em, -1, em, node.props);
      return { ...box, draw: together([body, 0, 0], [arrow, 0, -body.height - 0.03 * em]) };
    }
    const mark = { '^': '\u0302', 'ˆ': '\u0302', '~': '\u0303', '˜': '\u0303', '˙': '\u0307', '¨': '\u0308', 'ˇ': '\u030c', '˘': '\u0306', '´': '\u0301', '`': '\u0300' }[node.mark] ?? node.mark;
    const { text, face } = this.drawable(mark, this.context.face(faceProps('upright')));
    const ink = face.extent(text.codePointAt(0)!);
    // Over the middle of the letter as it leans, just clear of its top.
    const centre = body.width / 2 + body.slant / 2;
    const rise = Math.max(0, body.height + 0.05 * em - ink.bottom * em);
    return {
      ...box,
      draw: (x, y, out) => {
        body.draw(x, y, out);
        out.push({ kind: 'text', x: x + centre - ((ink.left + ink.right) / 2) * em, y: y - rise, text, face, size: em, color: colorOf(node.props) });
      },
    };
  }

  /* ----------------------------------------------------------- pieces */

  /**
   * An equation as pieces a line may break between: after an operation, a
   * relation, or a comma in running text (with the spaces typed behind it),
   * before an operation or relation in an equation of its own.
   */
  pieces(nodes: MathNode[], style: Style): (Box & { trail: number })[] {
    const atoms = this.atoms(nodes, style);
    const cuts = [0];
    for (let index = 1; index < atoms.length; index++) {
      if (style.level === 0) {
        if (atoms[index].kind === 'binary' || atoms[index].kind === 'relation') cuts.push(index);
        continue;
      }
      if (atoms[index].kind === 'space') continue;
      let last = index - 1;
      while (last > 0 && atoms[last].kind === 'space') last--;
      if (['binary', 'relation', 'comma'].includes(atoms[last].kind) && atoms[last].text?.text !== '.') cuts.push(index);
    }
    return cuts.map((from, index) => {
      const to = cuts[index + 1] ?? atoms.length;
      const box = this.pack(atoms.slice(from, to), style);
      const gap = to < atoms.length ? this.gapBefore(atoms, to, style) + this.lean(atoms[to - 1], atoms[to]) : 0;
      let trail = gap;
      for (let last = to - 1; last > from && atoms[last].kind === 'space'; last--) trail += atoms[last].width;
      return { ...box, width: box.width + gap, trail };
    });
  }
}

/** Outline of a bracket `tall` points high whose top is at `top`. */
function outline(character: string, width: number, top: number, tall: number, em: number): [string, ...Point[]][] {
  const thick = 0.085 * em;
  const thin = 0.03 * em;
  const bottom = top + tall;
  const middle = top + tall / 2;
  const flip = ')]}⟩⌋⌉'.includes(character);
  const x = (value: number) => (flip ? width - value : value);
  const p = (px: number, py: number): Point => [x(px), py];
  const box = (x0: number, y0: number, x1: number, y1: number): [string, ...Point[]][] => [['M', p(x0, y0)], ['L', p(x1, y0)], ['L', p(x1, y1)], ['L', p(x0, y1)], ['Z']];

  switch (character) {
    case '(':
    case ')': {
      const left = width * 0.22;
      const right = width * 0.9;
      const bow = tall * 0.27;
      return [
        ['M', p(right, top)],
        ['C', p(left + thick * 0.2, top + bow * 0.7), p(left, middle - bow * 0.55), p(left, middle)],
        ['C', p(left, middle + bow * 0.55), p(left + thick * 0.2, bottom - bow * 0.7), p(right, bottom)],
        ['L', p(right + thin, bottom - thin)],
        ['C', p(left + thick * 1.5, bottom - bow * 0.8), p(left + thick, middle + bow * 0.55), p(left + thick, middle)],
        ['C', p(left + thick, middle - bow * 0.55), p(left + thick * 1.5, top + bow * 0.8), p(right + thin, top + thin)],
        ['Z'],
      ];
    }
    case '{':
    case '}': {
      const left = width * 0.12;
      const right = width * 0.9;
      const spine = (left + right) / 2 - thick / 2;
      const hook = Math.min(tall * 0.16, 0.4 * em);
      return [
        ['M', p(right, top)],
        ['C', p(spine + thick * 0.4, top), p(spine, top + hook * 0.4), p(spine, top + hook)],
        ['L', p(spine, middle - hook)],
        ['C', p(spine, middle - hook * 0.35), p(left + thin, middle - thin), p(left, middle)],
        ['C', p(left + thin, middle + thin), p(spine, middle + hook * 0.35), p(spine, middle + hook)],
        ['L', p(spine, bottom - hook)],
        ['C', p(spine, bottom - hook * 0.4), p(spine + thick * 0.4, bottom), p(right, bottom)],
        ['L', p(right, bottom - thin)],
        ['C', p(spine + thick * 1.3, bottom - thin), p(spine + thick, bottom - hook * 0.5), p(spine + thick, bottom - hook)],
        ['L', p(spine + thick, middle + hook)],
        ['C', p(spine + thick, middle + hook * 0.4), p(spine + thick * 0.6, middle + thin), p(left + thick * 1.1, middle)],
        ['C', p(spine + thick * 0.6, middle - thin), p(spine + thick, middle - hook * 0.4), p(spine + thick, middle - hook)],
        ['L', p(spine + thick, top + hook)],
        ['C', p(spine + thick, top + hook * 0.5), p(spine + thick * 1.3, top + thin), p(right, top + thin)],
        ['Z'],
      ];
    }
    case '⟨':
    case '⟩': {
      const left = width * 0.18;
      const right = width * 0.85;
      return [['M', p(right, top)], ['L', p(left, middle)], ['L', p(right, bottom)], ['L', p(right - thick * 0.7, bottom)], ['L', p(left - thick * 0.7, middle)], ['L', p(right - thick * 0.7, top)], ['Z']];
    }
    case '[':
    case ']':
    case '⌊':
    case '⌋':
    case '⌈':
    case '⌉': {
      const left = width * 0.3;
      const foot = 0.055 * em;
      const spine = 0.065 * em;
      const upper = '[]⌈⌉'.includes(character);
      const lower = '[]⌊⌋'.includes(character);
      return [
        ['M', p(left, top)],
        ...(upper ? ([['L', p(width * 0.92, top)], ['L', p(width * 0.92, top + foot)], ['L', p(left + spine, top + foot)]] as [string, Point][]) : ([['L', p(left + spine, top)]] as [string, Point][])),
        ...(lower ? ([['L', p(left + spine, bottom - foot)], ['L', p(width * 0.92, bottom - foot)], ['L', p(width * 0.92, bottom)]] as [string, Point][]) : ([['L', p(left + spine, bottom)]] as [string, Point][])),
        ['L', p(left, bottom)],
        ['Z'],
      ];
    }
    case '‖':
    case '∥':
      return [...box(width * 0.3, top, width * 0.3 + 0.06 * em, bottom), ...box(width * 0.7 - 0.06 * em, top, width * 0.7, bottom)];
    default:
      return box(width / 2 - 0.03 * em, top, width / 2 + 0.03 * em, bottom);
  }
}

/** A piece of an equation, ready to stand on a line of text. */
export interface MathPiece {
  width: number;
  /** The part of the width that is only space, and may hang over a line's end. */
  trail: number;
  /** Room it needs above and below the baseline. */
  ascent: number;
  descent: number;
  draw: Draw;
}

export interface MathLine {
  pieces: MathPiece[];
  /** The equation's number, set against the right edge. */
  tag?: MathPiece;
}

/** Sets an equation; more than one line where it holds line breaks. */
export function setMath(nodes: MathNode[], display: boolean, size: number, context: MathContext): MathLine[] {
  const setter = new MathSetter(context);
  const style: Style = { size, level: display ? 0 : 1, roomy: display };
  const piece = (box: Box & { trail?: number }): MathPiece => ({
    width: box.width,
    trail: box.trail ?? 0,
    ascent: Math.max(K.strutUp * size, box.height + K.leading * size),
    descent: Math.max(K.strutDown * size, box.depth),
    draw: box.draw,
  });

  const lines: MathNode[][] = [[]];
  for (const node of nodes) {
    if (node.k === 'break') lines.push([]);
    else lines[lines.length - 1].push(node);
  }
  return lines
    .filter((line) => line.length > 0)
    .map((line) => {
      let body = line;
      let tag: MathNode[] | undefined;
      if (display) {
        // A numbered equation is an array of one row with the number behind #.
        const only = line.length === 1 ? line[0] : undefined;
        if (only?.k === 'grid' && only.equations && only.tags.some((entry) => entry)) {
          tag = only.tags.find((entry) => entry);
          body = only.rows.length === 1 ? only.rows[0].flat() : [{ ...only, tags: [] }];
        } else ({ body, tag } = splitTag(line));
      }
      return { pieces: setter.pieces(body, style).map(piece), tag: tag && piece(setter.row(tag, style)) };
    });
}
