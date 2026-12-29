/**
 * Typesets a parsed .docx into pages of positioned drawing operations, the
 * way Word does it: greedy line breaking on real glyph widths, Word's line
 * heights, paragraph spacing, tab stops, widow/orphan control, keep-with-next,
 * table rows that break across pages, floating objects placed against the
 * page, margin, or paragraph with text wrapping around them, and
 * headers/footers laid out per page.
 *
 * Every y coordinate is top-down in points, like the page Word shows.
 */

import type { LineCapStyle } from 'pdf-lib';
import { type Edges, lineEnds, outline, place, placeText, textRect, toSvg, type Turn, turnTo, uprightOnSide, withinTurn } from '../geometry';
import type { Anchor, Block, Cell, DocxDocument, Inline, Paragraph, Row, Section, Shape, Sides, Table } from './document';
import { drawBorder, drawSide, ParagraphBox, stronger, thickness } from './borders';
import { Face, fileFor, halfPoint, mapSymbols, symbolMetrics, widthTable } from './fonts';
import { type Link, sameLink } from './links';
import { setMath, type MathAlign, type MathPiece } from './math';
import { columnNeeds, fittedGrid, fixedGrid, naturalWidth, type CellWidth } from './table-grid';
import { drawGrounds, drawRules, type Span } from './underline';
import { automaticColor, formatNumber, type BorderLine, type CellMargins, type ParaProps, type RunProps, type TableWidth, type TabStop } from './styles';

/* ==========================================================================
   Output
   ========================================================================== */

export type DrawOp =
  | {
      kind: 'text';
      x: number;
      y: number;
      text: string;
      face: Face;
      size: number;
      color: string;
      opacity?: number;
      /** Width the text must span (kerned text); the glyphs are stretched to it. */
      width?: number;
      /** Extra space after each character, part of the width. */
      spacing?: number;
    }
  | {
      kind: 'rect';
      x: number;
      y: number;
      w: number;
      h: number;
      fill?: string;
      fillOpacity?: number;
      stroke?: string;
      strokeWidth?: number;
      strokeOpacity?: number;
    }
  | { kind: 'line'; x1: number; y1: number; x2: number; y2: number; color: string; width: number; dash?: number[] }
  /** An area that can be clicked, and the place of a bookmark. Neither shows. */
  | { kind: 'link'; x: number; y: number; w: number; h: number; link: Link }
  | { kind: 'bookmark'; x: number; y: number; name: string }
  | { kind: 'image'; x: number; y: number; w: number; h: number; image: string; crop?: { left: number; top: number; right: number; bottom: number }; opacity?: number }
  | {
      kind: 'path';
      d: string;
      fill?: string;
      fillOpacity?: number;
      stroke?: string;
      strokeWidth?: number;
      strokeOpacity?: number;
      dash?: number[];
      cap?: LineCapStyle;
    };

/** Stacking: behind-text objects, then the text layer, then objects in front. */
export interface Layered {
  layer: 0 | 1 | 2;
  order: number;
  op: DrawOp;
  /** The op is drawn in a plane of its own, turned and moved onto the page. */
  turn?: Turn;
  /** Shown only between these heights, of its own plane: text its box is too short for. */
  clip?: { top: number; bottom: number };
}

export interface LaidOutPage {
  width: number;
  height: number;
  ops: Layered[];
}

/* ==========================================================================
   Word's own layout constants — measured against Word, not the spec
   ========================================================================== */

/** "Exactly" line spacing puts the baseline at this fraction of the line. */
const EXACT_BASELINE = 0.8;

/**
 * In justified paragraphs Word squeezes word spaces to fit one more word on
 * a line. Measured against Word 365 with the exact glyph widths: lines that
 * needed spaces squeezed by 15.4% and 24.2% were taken; 25.3%, 25.7%, and
 * 26.8% were refused. So a space may shrink to 75% of its width. Without
 * this the text wraps a word earlier than Word on many lines.
 */
const MIN_SPACE_RATIO = 0.75;

/**
 * And only if the line would come out worse without the word: leaving it off
 * has to widen the spaces at least twice as much as taking it squeezes them.
 * Measured with short last words: 14% was taken against 30%, 15% refused
 * against 28%.
 */
const STRETCH_OVER_SQUEEZE = 2;

/**
 * In a document whose default East Asian font is one, Word justifies a line
 * with an equation on it as if the equation were East Asian text: the place
 * where it meets the words widens too, typed space or not, but by this much
 * less than the spaces between words do. Ems, measured at 8 and 12 points.
 */
const EQUATION_EDGE = 0.104;

/** Stacking order that puts headers and footers under body drawings. */
const CHROME_ORDER = -1e12;

/* ==========================================================================
   Items and lines
   ========================================================================== */

interface TextItem {
  t: 'text';
  text: string;
  face: Face;
  size: number;
  /** The size the run asks for, which its line is made for: superscripts, subscripts and small capitals are drawn smaller. */
  full: number;
  color: string;
  props: RunProps;
  width: number;
  /** Kerning against the text before it on the line, points (negative: closer). */
  closer: number;
  space: boolean;
  /** No break opportunity before this item (it continues a word). */
  glue: boolean;
  /** The line may break after it though no space follows: it ends in a hyphen or dash. */
  open?: boolean;
  /** An optional hyphen, drawn, this wide, only where the line breaks at it. */
  hyphen?: number;
  rise: number;
  /** Part of a list label — sized by, but not the basis of, line spacing. */
  label?: boolean;
}

interface TabItem {
  t: 'tab';
  face: Face;
  size: number;
  color: string;
  props: RunProps;
  ptab?: { align: 'left' | 'center' | 'right'; relativeTo: 'margin' | 'indent' };
  /** The tab after a list label. */
  label?: boolean;
}

interface BreakItem {
  t: 'break';
  type: 'line' | 'page' | 'column';
  face: Face;
  size: number;
}

interface DrawingItem {
  t: 'drawing';
  /** With the room its effects take around it, which text keeps clear of too. */
  width: number;
  height: number;
  around: Sides;
  shapes: Shape[];
  link?: Link;
  glue: boolean;
  /** The turn of the cell's text around it, in which it stands upright. */
  within?: 90 | 270;
}

/** A piece of an equation; the line may break between pieces. */
interface MathItem extends MathPiece {
  t: 'math';
  size: number;
  glue: boolean;
  /** The line may break after it. */
  open: boolean;
  /** An equation on lines of its own: how it is aligned, its widest line, and its number. */
  display?: { align: MathAlign; first: boolean; widest: number; tag?: MathPiece };
}

interface AnchorItem {
  t: 'anchor';
  anchor: Anchor;
}

type Item = TextItem | TabItem | BreakItem | DrawingItem | MathItem | AnchorItem;

interface Placed {
  item: Item;
  x: number;
  width: number;
  /** Tab leader to draw across this span. */
  leader?: { from: number; to: number; char: string };
  /** Where an equation's number goes, from the equation's start. */
  tag?: number;
}

const isSpace = ({ item }: Placed) => item.t === 'text' && item.space;
/** Width of one of the spaces typed in a row. */
const oneSpace = ({ item, width }: Placed) => (item.t === 'text' ? width / Math.max(1, item.text.length) : 0);

interface Line {
  placed: Placed[];
  /** Where the line's text ends (trailing spaces excluded). */
  end: number;
  start: number;
  limit: number;
  ascent: number;
  descent: number;
  height: number;
  baseline: number;
  /** How far highlighting reaches above and below the baseline. */
  ground: { above: number; below: number };
  pageBreak: boolean;
  endsWithBreak: boolean;
  last: boolean;
  /** Already aligned: an equation keeps its own alignment, not the paragraph's. */
  settled: boolean;
  /**
   * Line-spacing space below the text. Word lets it hang past the bottom
   * margin: a line fits a page when its text does.
   */
  hang: number;
}

export interface LayoutContext {
  doc: DocxDocument;
  face: (props: RunProps) => Face;
  /** Mathematical signs the text fonts lack. */
  symbols?: () => Face;
  pageNumber?: number;
  totalPages?: number;
  pageFormat?: string;
  /** Set for text running up or down a shape: its lines stand further apart. */
  vertical?: boolean;
  /** Set in a cell with turned text, whose pictures stay upright. */
  turn?: 90 | 270;
  /** The colour of the table cell or shape the text is in. */
  backdrop?: string;
  /** Set inside a table cell: whether that table's columns are fixed, or make room for what is in them. */
  within?: 'fixed' | 'fitted';
  /** Set inside a floating table: since Word 2013 a paragraph there does not keep its lines together. */
  loose?: boolean;
  /** Set in the page's own text, for the tables that go by the page or its margins. */
  reach?: Reach;
  /** Reports where each body paragraph's first line landed (page index, top). */
  onParagraph?: (paragraph: Paragraph, page: number, top: number, heights: number[]) => void;
}

function fontName(props: RunProps, doc: DocxDocument): string {
  if (props.font) return props.font;
  const theme = props.fontTheme ?? 'minorHAnsi';
  return theme.startsWith('major') ? doc.theme.majorFont : doc.theme.minorFont;
}

export function faceKey(props: RunProps, doc: DocxDocument): string {
  const name = fontName(props, doc);
  const file = fileFor(name, Boolean(props.bold), Boolean(props.italic));
  const special = symbolMetrics(name) || widthTable(name, Boolean(props.bold), Boolean(props.italic));
  return special ? file + '|' + name.trim().toLowerCase() : file;
}

/* ==========================================================================
   Paragraph → items
   ========================================================================== */

const SIZE_DEFAULT = 11;

/** Small capitals, against the size of the run's capitals. */
const SMALL_CAPITALS = 0.8;

/** In capitals, as Word sets them: a letter with no capital of its own (ß) stays. */
const capitals = (text: string) => text.replace(/\p{Ll}/gu, (letter) => (letter.toUpperCase().length === letter.length ? letter.toUpperCase() : letter));

/** One line of Cambria Math, per point of its size. */
const MATH_LINE = 2401 / 2048;

function sizeOf(props: RunProps): number {
  return props.size ?? SIZE_DEFAULT;
}

/** Whether a run is set with its font's kerning: `w:kern` names the size it starts at. */
const kerned = (props: RunProps) => Boolean(props.kern) && sizeOf(props) >= props.kern!;

/** Width of a run's text, with the spacing and kerning the run asks for. */
const runWidth = (text: string, face: Face, size: number, props: RunProps) => face.width(text, size, kerned(props)) + (props.spacing ?? 0) * [...text].length;

function itemsOf(paragraph: Paragraph, context: LayoutContext): Item[] {
  const items: Item[] = [];
  const doc = context.doc;
  const ground = paragraph.props.shading ?? context.backdrop;
  const ink = (props: RunProps) => (props.color && props.color !== 'auto' ? props.color : automaticColor(props.shading ?? ground));
  /** An equation's drawing, its automatic colour settled. */
  const inked = (draw: MathPiece['draw']): MathPiece['draw'] => (x, y, ops) => {
    const from = ops.length;
    draw(x, y, ops);
    const settle = (color: string | undefined) => (color === 'auto' ? automaticColor(ground) : color);
    for (let index = from; index < ops.length; index++) {
      const op = ops[index];
      if (op.kind === 'text' || op.kind === 'line') ops[index] = { ...op, color: settle(op.color)! };
      else if (op.kind === 'rect') ops[index] = { ...op, fill: settle(op.fill) };
      else if (op.kind === 'path') ops[index] = { ...op, fill: settle(op.fill), stroke: settle(op.stroke) };
    }
  };

  const pushText = (raw: string, props: RunProps, label = false) => {
    const face = context.face(props);
    const text = mapSymbols(raw, fontName(props, doc));
    const full = sizeOf(props);
    const scripted = props.vertAlign === 'superscript' || props.vertAlign === 'subscript';
    const { size, rise } = scripted ? face.script(full, props.vertAlign === 'subscript') : { size: full, rise: 0 };
    if (props.caps || !props.smallCaps) return pushSized(props.caps ? capitals(text) : text, props, face, size, rise, label);
    // Small capitals: what was typed small, and the spaces, shrink; capitals,
    // figures and signs keep their size.
    for (const part of text.match(/[\p{Ll}\s]+|[^\p{Ll}\s]+/gu) ?? []) {
      pushSized(capitals(part), props, face, /^[\p{Ll}\s]/u.test(part) ? halfPoint(size * SMALL_CAPITALS) : size, rise, label);
    }
  };

  const pushSized = (text: string, props: RunProps, face: Face, size: number, scriptRise: number, label: boolean) => {
    const full = sizeOf(props);
    const rise = scriptRise + (props.position ?? 0);
    const color = ink(props);
    // Words and spaces become separate items; a word may also break after a
    // hyphen or dash, as Word allows.
    const parts = text.match(/[  　]+|[^  　]+/g) ?? [];
    const kerning = kerned(props);
    for (const part of parts) {
      const isSpace = /^[ 　]+$/.test(part);
      const pieces = isSpace ? [part] : part.split(/(?<=[-‐‒–—](?=\S))|(?=\u00ad)|(?<=\u00ad)/);
      pieces.forEach((whole, index) => {
        const open = /[-‐‒–—]$/.test(whole);
        const optional = whole === '\u00ad';
        // Not every font has the hyphens that are not a minus sign too.
        const piece = optional ? '' : whole.replace(/[\u2010\u2011]/g, '-').replace(/\u2012/g, face.has(0x2012) ? '\u2012' : '–');
        const previous = items[items.length - 1];
        const glue =
          !isSpace &&
          previous !== undefined &&
          ((previous.t === 'text' && !previous.space && !previous.open) || previous.t === 'drawing' || previous.t === 'math');
        // Kerned against what stands before it, in another run too; a new font
        // or size starts afresh.
        const follows = kerning && previous?.t === 'text' && previous.face === face && previous.size === size && kerned(previous.props);
        const closer = follows && previous.text && piece ? face.kern(previous.text[previous.text.length - 1], piece[0]) * size : 0;
        items.push({
          t: 'text',
          text: piece,
          face,
          size,
          full,
          color,
          props,
          width: runWidth(piece, face, size, props),
          closer,
          space: isSpace,
          glue,
          open,
          hyphen: optional ? runWidth('-', face, size, props) : undefined,
          rise,
          label,
        });
      });
    }
  };

  if (paragraph.label && !paragraph.label.props.vanish) {
    pushText(paragraph.label.text, paragraph.label.props, true);
    const labelFace = context.face(paragraph.label.props);
    if (paragraph.label.suffix === 'tab') {
      items.push({ t: 'tab', face: labelFace, size: sizeOf(paragraph.label.props), color: ink(paragraph.label.props), props: paragraph.label.props, label: true });
    } else if (paragraph.label.suffix === 'space') {
      pushText(' ', paragraph.label.props, true);
    }
  }

  for (const inline of paragraph.inlines) {
    switch (inline.kind) {
      case 'text':
        pushText(inline.text, inline.props);
        break;
      case 'tab':
        items.push({ t: 'tab', face: context.face(inline.props), size: sizeOf(inline.props), color: ink(inline.props), props: inline.props, ptab: inline.ptab });
        break;
      case 'break':
        // A page or column cannot end inside a table: there Word passes over the break.
        if (context.within && inline.type !== 'line') break;
        items.push({ t: 'break', type: inline.type, face: context.face(inline.props), size: sizeOf(inline.props) });
        break;
      case 'field': {
        const value =
          inline.field === 'PAGE'
            ? formatNumber(context.pageNumber ?? 1, context.pageFormat ?? 'decimal')
            : String(context.totalPages ?? context.pageNumber ?? 1);
        pushText(value, inline.props);
        break;
      }
      case 'drawing': {
        const previous = items[items.length - 1];
        const width = inline.width + inline.around.left + inline.around.right;
        const height = inline.height + inline.around.top + inline.around.bottom;
        items.push({
          t: 'drawing',
          width: context.turn ? height : width,
          height: context.turn ? width : height,
          within: context.turn,
          around: inline.around,
          shapes: inline.shapes,
          link: inline.link,
          glue: previous !== undefined && previous.t === 'text' && !previous.space,
        });
        break;
      }
      case 'math': {
        const size = sizeOf(inline.props);
        const face = context.face(inline.props);
        const lineBreak = (): BreakItem => ({ t: 'break', type: 'line', face, size });
        const lines = setMath(inline.nodes, inline.display, size, context);
        const widest = Math.max(0, ...lines.map(({ pieces }) => pieces.reduce((sum, piece) => sum + piece.width, 0)));
        lines.forEach(({ pieces, tag }, row) => {
          if (row > 0) items.push(lineBreak());
          pieces.forEach((piece, index) => {
            const previous = items[items.length - 1];
            items.push({
              t: 'math',
              ...piece,
              draw: inked(piece.draw),
              size,
              glue: index === 0 && previous !== undefined && ((previous.t === 'text' && !previous.space) || previous.t === 'math'),
              open: index < pieces.length - 1,
              display: inline.display ? { align: inline.align, first: index === 0, widest, tag: index === 0 && tag ? { ...tag, draw: inked(tag.draw) } : undefined } : undefined,
            });
          });
        });
        break;
      }
      case 'anchor':
        items.push({ t: 'anchor', anchor: inline.anchor });
        break;
    }
  }

  return items;
}

/** Writing without spaces between words, where a line may end after any letter. */
const UNSPACED = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}\u3000-\u303f\uff00-\uffef]/u;

/**
 * The least width a paragraph needs, its indents too, and what it takes without
 * wrapping. Before Word 2013 a first-line indent did not count.
 */
function paragraphWidths({ props }: Paragraph, items: Item[], modern: boolean, defaultTab: number): { min: number; max: number } {
  const [left, right] = [props.indLeft ?? 0, props.indRight ?? 0];
  let [min, max] = [0, 0];
  /** Where the line would be, and the word on it; and where the word would start on a line of its own. */
  let x = left + (modern ? (props.firstLine ?? 0) : Math.min(0, props.firstLine ?? 0));
  let start = x;
  let word = 0;
  /** A tab goes with the word behind it. */
  let tabbed = false;
  const stops = tabStops(props);
  for (const item of items) {
    if (item.t === 'anchor') continue;
    if (item.t === 'break') {
      [x, start, word, tabbed] = [left, left, 0, false];
      continue;
    }
    if (item.t === 'tab') {
      const stop = stops.find(({ pos }) => pos > x + 0.01);
      let next = stop ? (stop.align === 'left' ? stop.pos : x) : (Math.floor(x / defaultTab + 1e-6) + 1) * defaultTab;
      if ((props.firstLine ?? 0) < 0 && x < left - 0.01 && (!stop || stop.pos > left)) next = left;
      if (item.ptab) next = x;
      [start, word, tabbed] = [left, next - x, true];
      x = next;
      continue;
    }
    x += item.width;
    if (item.t === 'text' && item.space) {
      [start, word, tabbed] = [left, 0, false];
      continue;
    }
    if (!item.glue && !tabbed && word > 0) [start, word] = [left, 0];
    tabbed = false;
    if (item.t === 'text' && item.hyphen !== undefined) {
      min = Math.max(min, start + word + item.hyphen + right);
      [start, word] = [left, 0];
      continue;
    }
    if (item.t === 'text' && UNSPACED.test(item.text)) {
      word = Math.max(...item.text.split(new RegExp(`(${UNSPACED.source})`, 'u')).map((part) => runWidth(part, item.face, item.size, item.props)));
    } else word += item.width;
    min = Math.max(min, start + word + right);
    max = Math.max(max, x + right);
  }
  return { min, max };
}

/* ==========================================================================
   Line breaking
   ========================================================================== */

function tabStops(props: ParaProps): TabStop[] {
  return (props.tabs ?? []).filter((tab) => tab.align !== 'clear' && tab.align !== 'bar');
}

const LEADER: Record<string, string> = { dot: '.', hyphen: '-', underscore: '_', middleDot: '·', heavy: '_' };

/**
 * Where a line may go: a stretch of the column, in column coordinates. Text
 * wrapping around a floating object is set in such stretches.
 */
interface Range {
  from: number;
  to: number;
}

/** A line broken but not yet taken, and where the next one starts. */
interface Attempt {
  line: Line;
  next: number;
  /** A word split by character leaves its rest to be put back in the items. */
  rest?: { at: number; item: TextItem };
}

/**
 * Word does not set an empty line (a bare paragraph mark) in a gap beside a
 * floating object narrower than this. Measured: 8pt gaps were skipped, 12pt
 * gaps took a stack of empty paragraphs.
 */
const EMPTY_LINE_MIN_GAP = 10;

/**
 * What lines running up or down a shape gain above and below, ems. Measured
 * on four fonts from 8 to 28pt.
 */
const VERTICAL_LINE = { above: 0.0145, below: 0.0165 };

/** A line length no paragraph fills. */
const UNBROKEN = 1e5;

/** How far the later lines of a long equation are set in: Word's default. */
const MATH_WRAP_INDENT = 72;

/**
 * Breaks a paragraph into lines one at a time. Most lines use the column's
 * full width; beside a floating object a line is tried in a narrower range,
 * and refused when not even its first word fits there — Word then moves on.
 */
class LineBreaker {
  private readonly props: ParaProps;
  private readonly indLeft: number;
  private readonly firstLine: number;
  private readonly fullLimit: number;
  private readonly stops: TabStop[];
  private readonly defaultTab: number;
  private readonly markFace: Face;
  private readonly markSize: number;
  private readonly squeezes: boolean;
  private readonly eastAsian: boolean;
  private readonly vertical: boolean;
  private readonly items: Item[];
  private readonly width: number;
  private i = 0;
  private emitted = 0;
  /** The line just taken ended in a line break. */
  private opened = false;
  /** How far a right- or centre-aligned list number sits left of the indent. */
  private readonly labelShift: number = 0;
  /** Where the current equation's first line starts. */
  private mathStart = 0;

  constructor(paragraph: Paragraph, items: Item[], width: number, context: LayoutContext) {
    const props = paragraph.props;
    this.props = props;
    this.items = items;
    this.width = width;
    this.indLeft = props.indLeft ?? 0;
    this.firstLine = props.firstLine ?? 0;
    this.fullLimit = width - (props.indRight ?? 0);
    this.stops = tabStops(props);
    this.defaultTab = context.doc.settings.defaultTabStop || 36;
    this.markFace = context.face(paragraph.mark);
    this.markSize = sizeOf(paragraph.mark);
    this.eastAsian = context.doc.styles.eastAsian;
    this.vertical = Boolean(context.vertical);
    this.squeezes = props.align === 'both' || props.align === 'distribute';
    // A right-aligned number ends at the indent (lvlJc="right"), so 1.1 and
    // 1.10 line up on their last digit; a centred one straddles it.
    const align = paragraph.label?.align;
    if (align === 'right' || align === 'center') {
      let labelWidth = 0;
      for (const item of items) {
        if (item.t !== 'text' || !item.label || item.space) break;
        labelWidth += item.width;
      }
      this.labelShift = align === 'right' ? labelWidth : labelWidth / 2;
    }
  }

  /**
   * Every item is on a line, and there is at least one line. A line break
   * always opens another line: at the end of a paragraph, an empty one.
   */
  done(): boolean {
    return this.emitted > 0 && this.i >= this.items.length && !this.opened;
  }

  /** Whether what is left is only floating objects and the paragraph mark. */
  private emptyRest(): boolean {
    for (let j = this.i; j < this.items.length; j++) if (this.items[j].t !== 'anchor') return false;
    return true;
  }

  /** Takes the line from `attempt`, moving past its items. */
  commit(attempt: Attempt): Line {
    if (attempt.rest) this.items.splice(attempt.rest.at, 0, attempt.rest.item);
    let i = attempt.next;
    // Leading spaces after an automatic wrap are dropped, as Word does.
    while (!attempt.line.endsWithBreak && i < this.items.length && this.items[i].t === 'text' && (this.items[i] as TextItem).space) i++;
    this.i = i;
    this.emitted++;
    this.opened = attempt.line.endsWithBreak && !attempt.line.pageBreak;
    attempt.line.last = i >= this.items.length && !this.opened;
    return attempt.line;
  }

  /** Where a tab starting at x goes, and how it aligns the text after it. */
  private nextStop(x: number): TabStop {
    const custom = this.stops.find((stop) => stop.pos > x + 0.01);
    // A hanging indent acts as a tab stop, the way numbered lists line up.
    if (this.firstLine < 0 && x < this.indLeft - 0.01 && (!custom || custom.pos > this.indLeft)) {
      return { pos: this.indLeft, align: 'left', leader: 'none' };
    }
    if (custom) return custom;
    const pos = (Math.floor(x / this.defaultTab + 1e-6) + 1) * this.defaultTab;
    return { pos, align: 'left', leader: 'none' };
  }

  /** Width of the text after index `from` up to the next tab or break. */
  private segmentWidth(from: number): number {
    let total = 0;
    for (let j = from; j < this.items.length; j++) {
      const item = this.items[j];
      if (item.t === 'tab' || item.t === 'break') break;
      if (item.t === 'text' || item.t === 'drawing' || item.t === 'math') total += item.width;
      if (item.t === 'text' && j > from) total += item.closer;
    }
    return total;
  }

  /**
   * Breaks the next line without taking it. Given a `range`, the line must
   * fit in it: null when not even its first word does.
   */
  attempt(range?: Range): Attempt | null {
    const { items, indLeft, firstLine, squeezes } = this;
    const strict = range !== undefined;
    const head = items[this.i];
    // An equation with a line to itself takes no first-line indent.
    const equation = head?.t === 'math' ? head.display : undefined;
    const indentStart = this.emitted === 0 && !equation ? indLeft + firstLine : indLeft;
    const start = range ? Math.max(indentStart, range.from) : indentStart;
    const limit = range ? Math.min(this.fullLimit, range.to) : this.fullLimit;
    // An empty line needs a gap of some width, and its indent inside it.
    if (strict && this.emptyRest() && (limit - range.from < EMPTY_LINE_MIN_GAP || limit < start - 0.01)) return null;

    const carriesOn = equation !== undefined && !equation.first;
    let x = this.emitted === 0 ? start - this.labelShift : carriesOn ? Math.max(start, this.mathStart + MATH_WRAP_INDENT) : start;
    const placed: Placed[] = [];
    let lastBreak = -1;
    /** Space width after the last tab that justification may squeeze. */
    let squeezable = 0;
    let pageBreak = false;
    let endsWithBreak = false;
    let hasContent = false;
    /** How far text may go: past the limit behind some tabs. */
    let reach = limit;
    let rest: Attempt['rest'];

    let j = this.i;
    for (; j < items.length; j++) {
      const item = items[j];

      if (item.t === 'break') {
        placed.push({ item, x, width: 0 });
        endsWithBreak = true;
        pageBreak = item.type === 'page' || item.type === 'column';
        j++;
        break;
      }

      if (item.t === 'anchor') {
        placed.push({ item, x, width: 0 });
        continue;
      }

      if (item.t === 'tab') {
        const width = this.width;
        const stop: TabStop = item.ptab
          ? {
              pos:
                item.ptab.align === 'right'
                  ? item.ptab.relativeTo === 'indent' ? this.fullLimit : width
                  : item.ptab.align === 'center'
                    ? (item.ptab.relativeTo === 'indent' ? (indLeft + this.fullLimit) / 2 : width / 2)
                    : item.ptab.relativeTo === 'indent' ? indLeft : 0,
              align: item.ptab.align,
              leader: 'none',
            }
          : this.nextStop(x);
        // A stop at or past the right indent lets its text use the indent; a
        // right-aligned one past the margin counts as standing at it. Where
        // its text would not even fit right behind the text before it, the
        // tab goes to the next line, and draws its leader there.
        let end = stop.pos;
        if (!range && this.stops.includes(stop)) {
          const edge = stop.pos >= limit - 0.01 ? Math.max(limit, this.width) : limit;
          if (stop.align === 'right') {
            const segment = this.segmentWidth(j + 1);
            if (hasContent && x + segment > edge + 0.01) break;
            end = Math.min(end, edge);
          }
          reach = edge;
        }
        let target = end;
        if (stop.align === 'right') target = Math.max(x, end - this.segmentWidth(j + 1));
        else if (stop.align === 'center') target = Math.max(x, stop.pos - this.segmentWidth(j + 1) / 2);
        else if (stop.align === 'decimal') target = Math.max(x, stop.pos - this.segmentWidth(j + 1));
        // A tab past the right edge wraps to the next line in Word; clamping
        // keeps it on this line, which is what short documents need.
        if (target > limit && stop.align === 'left' && hasContent) target = Math.max(x, limit);
        const entry: Placed = { item, x, width: Math.max(0, target - x) };
        if (stop.leader !== 'none' && target - x > 1) {
          entry.leader = { from: x, to: target, char: LEADER[stop.leader] ?? '.' };
        }
        placed.push(entry);
        x = target;
        lastBreak = placed.length - 1;
        squeezable = 0;
        hasContent = true;
        continue;
      }

      const itemWidth = item.width;
      const typedSpace = item.t === 'text' && item.space;
      if (item.t === 'text' && hasContent) x += item.closer;

      if (typedSpace) {
        placed.push({ item, x, width: itemWidth });
        x += itemWidth;
        lastBreak = placed.length - 1;
        const beside = this.eastAsian && placed[placed.length - 2]?.item.t === 'math' ? oneSpace(placed[placed.length - 1]) : 0;
        if (squeezes) squeezable += (itemWidth - beside) * (1 - MIN_SPACE_RATIO);
        continue;
      }

      // Every space before this word can give, the one right before it too:
      // if the word fits, that space sits between words. Measured: Word took
      // a word needing 22.9% of all ten spaces on the line.
      // Not the ones beside an equation, where that counts as East Asian text.
      const before = placed[placed.length - 1];
      if (squeezes && this.eastAsian && item.t === 'math' && before && isSpace(before)) squeezable = Math.max(0, squeezable - oneSpace(before) * (1 - MIN_SPACE_RATIO));
      const give = squeezes ? squeezable : 0;

      const ink = item.t === 'math' ? itemWidth - item.trail : itemWidth;
      if (hasContent && (x + ink > reach + give + 0.01 || (x + ink > reach + 0.01 && !this.worthSqueezing(placed, lastBreak, reach, x + ink - reach, give / (1 - MIN_SPACE_RATIO))))) {
        const glued = (item.t === 'text' || item.t === 'math') && item.glue;
        if (glued && lastBreak < 0) {
          // A word longer than the line: Word breaks it where it must.
          if (strict) return null;
          break;
        }
        if (glued && lastBreak >= 0) {
          // Carry the whole word, including the parts already placed.
          const keep = placed.slice(0, lastBreak + 1);
          const dropped = placed.length - keep.length;
          placed.length = keep.length;
          j -= dropped;
        }
        break;
      }

      if (x + itemWidth > limit + 0.01 && !hasContent) {
        // Beside a floating object, a first word that does not fit sends the
        // line elsewhere.
        if (strict) return null;
        if (item.t === 'text' && itemWidth > limit - start) {
          // A single word wider than the whole line is split by character.
          let piece = '';
          for (const character of item.text) {
            if (x + runWidth(piece + character, item.face, item.size, item.props) > limit && piece) break;
            piece += character;
          }
          const remainder = item.text.slice(piece.length);
          const head: TextItem = { ...item, text: piece, width: runWidth(piece, item.face, item.size, item.props) };
          placed.push({ item: head, x, width: head.width });
          x += head.width;
          if (remainder) rest = { at: j + 1, item: { ...item, text: remainder, width: runWidth(remainder, item.face, item.size, item.props), glue: false } };
          hasContent = true;
          j++;
          break;
        }
      }

      placed.push({ item, x, width: itemWidth });
      x += itemWidth;
      hasContent = true;
      if (item.t !== 'drawing' && item.open) lastBreak = placed.length - 1;
      if (item.t === 'text' && item.hyphen !== undefined && x + item.hyphen <= reach + 0.01) lastBreak = placed.length - 1;
    }

    const last = placed[placed.length - 1];
    if (!endsWithBreak && j < items.length && last?.item.t === 'text' && last.item.hyphen !== undefined) {
      last.width = last.item.hyphen;
      last.item = { ...last.item, text: '-', width: last.width };
    }

    // Beside an object, a list label does not go on a line of its own: the
    // label and the first word it introduces go together or not at all.
    if (strict && !this.emptyRest()) {
      const real = placed.some(({ item }) => (item.t === 'text' && !item.space && !item.label) || item.t === 'drawing' || item.t === 'math');
      if (!real && !endsWithBreak) return null;
    }

    const line = this.finish(placed, start, limit, pageBreak, endsWithBreak);
    if (reach > limit) line.limit = Math.max(limit, line.end);
    return { line, next: j, rest };
  }

  /** Whether a line is better squeezed by `need` than broken at its last chance. */
  private worthSqueezing(placed: Placed[], lastBreak: number, limit: number, need: number, spaces: number): boolean {
    let last = lastBreak;
    let left = spaces;
    while (last >= 0 && isSpace(placed[last])) left -= placed[last--].width;
    // Nothing to widen: the word is all that can fill the line.
    if (last < 0 || left < 0.01) return true;
    const slack = limit - placed[last].x - placed[last].width;
    return slack / left >= (STRETCH_OVER_SQUEEZE * need) / spaces;
  }

  /** Moves an equation on a line of its own to where its alignment puts it. */
  private alignMath(placed: Placed[], end: number, limit: number): boolean {
    const lead = placed.find(({ item }) => item.t === 'math');
    if (lead?.item.t !== 'math' || !lead.item.display) return false;
    const { align, first, widest, tag } = lead.item.display;
    const slack = Math.max(0, limit - end);
    // The lines of a group start together; the widest is the one centred.
    const grouped = first ? Math.min(slack / 2, Math.max(0, limit - lead.x - widest) / 2) : 0;
    const shift = align === 'right' ? slack : align === 'left' ? 0 : align === 'centerGroup' ? grouped : slack / 2;
    for (const entry of placed) entry.x += shift;
    if (first) this.mathStart = lead.x;
    if (tag) lead.tag = Math.max(end + shift - lead.x, limit - tag.width - lead.x);
    return true;
  }

  private finish(placed: Placed[], start: number, limit: number, pageBreak: boolean, endsWithBreak: boolean): Line {
    const { props, markFace, markSize } = this;
    let end = start;
    let ascent = 0;
    let descent = 0;
    let visible = false;
    let picture = 0;
    /** One line of the text's own font: what multiple spacing multiplies. */
    let base = 0;
    for (const entry of placed) {
      const item = entry.item;
      if (item.t === 'text') {
        // Spaces never size their line, whatever their own size: not among
        // words, nor on a line of nothing else.
        if (item.space) continue;
        const reach = item.face.reach(item.text);
        if (!item.label) base = Math.max(base, (reach.ascent + reach.descent) * item.full);
        end = Math.max(end, entry.x + entry.width);
        // A font's external leading sits above its ascent, so the line's top
        // part is the tallest ascent-plus-leading, not the two maxima added.
        // Superscripts and small capitals take the room of full-sized text;
        // only text raised or lowered by hand reaches further.
        const raised = item.props.position ?? 0;
        ascent = Math.max(ascent, reach.ascent * item.full + raised);
        descent = Math.max(descent, reach.descent * item.full - raised);
        visible = true;
      } else if (item.t === 'drawing') {
        end = Math.max(end, entry.x + entry.width);
        picture = Math.max(picture, item.height);
      } else if (item.t === 'math') {
        end = Math.max(end, entry.x + entry.width - item.trail);
        ascent = Math.max(ascent, item.ascent);
        descent = Math.max(descent, item.descent);
        base = Math.max(base, MATH_LINE * item.size);
        visible = true;
      } else if (item.t === 'tab') {
        // A tab never sizes its line. Measured: a 36pt tab among 11pt text,
        // at the start, middle, or end, left the line 13.44pt like the rest.
        end = Math.max(end, entry.x + entry.width);
      }
    }
    // The paragraph mark sizes a line with nothing visible on it: a line of
    // 5pt or 36pt spaces ending in a 12pt mark is a 12pt line in Word, and an empty
    // line is sized by the mark alone. Beside visible text it does not count
    // — measured: an 11pt line ending in a 36pt mark stayed 13.44pt.
    if (!visible) {
      ascent = Math.max(ascent, (markFace.ascent + markFace.leading) * markSize);
      descent = Math.max(descent, markFace.descent * markSize);
      if (!visible) base = Math.max(base, markFace.lineHeight(markSize));
    }
    // A line holding only a picture is as tall as the picture — Word adds no
    // descent under it. Measured on three screenshots: the line is the
    // picture's height plus the line-spacing extra, nothing more.
    if (picture > 0) {
      if (visible) ascent = Math.max(ascent, picture);
      else if (picture >= ascent + descent) {
        ascent = picture;
        descent = 0;
      } else ascent = Math.max(ascent, picture);
    }

    if (this.vertical) {
      const size = Math.max(0, ...placed.map(({ item }) => (item.t === 'text' && !item.space ? item.full : 0))) || markSize;
      ascent += VERTICAL_LINE.above * size;
      descent += VERTICAL_LINE.below * size;
    }

    const settled = this.alignMath(placed, end, limit);

    const natural = ascent + descent;
    let height = natural;
    let baseline = ascent;
    const rule = props.lineRule ?? 'auto';
    const value = props.line ?? 240;

    if (rule === 'exact') {
      height = value;
      baseline = value * EXACT_BASELINE;
    } else if (rule === 'atLeast') {
      height = Math.max(natural, value);
      baseline = height - descent;
    } else {
      // Multiple spacing scales one line of the text's own font; anything
      // taller on the line (a picture, a Symbol bullet) adds only its excess.
      // Measured against Word: a 1.5-spaced Arial 12 line is 20.7pt whatever
      // the paragraph mark's font, and 21.54pt with a Symbol bullet — not 1.5
      // times the taller natural height. Empty and picture-only lines use the
      // paragraph mark's font.
      const single = base || markFace.lineHeight(markSize);
      height = natural + (value / 240 - 1) * single;
      // Less than single spacing takes from above and below the text alike.
      if (height < natural && picture === 0 && !placed.some(({ item }) => item.t === 'math')) baseline = ascent * Math.max(0, height / natural);
    }
    const whole = rule === 'exact' || height < natural;

    return {
      placed,
      end,
      start,
      limit,
      ascent,
      descent,
      height,
      baseline,
      ground: whole ? { above: baseline, below: height - baseline } : { above: ascent, below: descent },
      pageBreak,
      endsWithBreak,
      last: false,
      settled,
      hang: rule === 'auto' ? Math.max(0, height - natural) : 0,
    };
  }
}

/** All of a paragraph's lines at the column's full width. */
function breakLines(paragraph: Paragraph, items: Item[], width: number, context: LayoutContext): Line[] {
  const breaker = new LineBreaker(paragraph, items, width, context);
  const lines: Line[] = [];
  while (!breaker.done()) lines.push(breaker.commit(breaker.attempt()!));
  return lines;
}

/* ==========================================================================
   Pages and flows
   ========================================================================== */

interface AnchorRequest {
  anchor: Anchor;
  /** Top of the paragraph and of its line, and the text column's left edge. */
  paraTop: number;
  lineTop: number;
  columnLeft: number;
  /** Already placed (objects inside table cells), in the same frame as paraTop. */
  fixed?: { x: number; y: number };
}

/** An area text flows around: a floating object with text wrapping. */
interface Exclusion {
  x0: number;
  x1: number;
  y0: number;
  y1: number;
  side: Anchor['wrapSide'];
  /** Top-and-bottom wrapping: no text beside it at all. */
  full: boolean;
  /** A floating table. */
  table?: boolean;
  /** One that may not overlap another. */
  apart?: boolean;
  /** Tight wrapping follows this outline (page coordinates), kept `gap` away from it. */
  polygon?: { x: number; y: number }[];
  gap?: { left: number; right: number };
}

/**
 * How far across an object reaches between `top` and `bottom`. A tight
 * wrap follows its outline line by line, so a slanted edge gives each line a
 * slightly different width — Word set two empty lines beside a picture and
 * the third, where the outline had crept 0.2pt wider, below it.
 */
function reach(e: Exclusion, top: number, bottom: number): { x0: number; x1: number } | null {
  if (!e.polygon || !e.gap) return { x0: e.x0, x1: e.x1 };
  let low = Infinity;
  let high = -Infinity;
  const points = e.polygon;
  for (let index = 0; index < points.length; index++) {
    const a = points[index];
    const b = points[(index + 1) % points.length];
    const from = Math.max(top, Math.min(a.y, b.y));
    const to = Math.min(bottom, Math.max(a.y, b.y));
    if (from > to) continue;
    for (const y of [from, to]) {
      const x = a.y === b.y ? a.x : a.x + ((b.x - a.x) * (y - a.y)) / (b.y - a.y);
      low = Math.min(low, x, a.y === b.y ? b.x : x);
      high = Math.max(high, x, a.y === b.y ? b.x : x);
    }
  }
  if (low === Infinity) return null;
  return { x0: low - e.gap.left, x1: high + e.gap.right };
}

/** Where a floating table lands, for the text above it on its page to flow around it. */
interface Foreseen {
  page: number;
  top: number;
  area: Exclusion;
  /** What was left of the page below the text it is anchored in. */
  room: number;
}

/** Where the text stood before a block, to go back to. */
interface Place {
  pages: number;
  page: PageState;
  ops: number;
  anchors: number;
  exclusions: Exclusion[];
  y: number;
  counter: number;
  previous: { after: number } | null;
  pendingPageBreak: boolean;
  adrift: boolean;
}

/** From where to where the page and its margins reach across, seen from the text's own origin. */
interface Reach {
  page: Range;
  margin: Range;
  /** A table does not get out: those in a cell. */
  closed?: boolean;
  /** The same downwards, in a header or footer. */
  down?: { page: Range; margin: Range };
}

interface PageState {
  index: number;
  section: Section;
  sectionIndex: number;
  /** Page number within the numbering sequence. */
  number: number;
  firstOfSection: boolean;
  /** An empty sheet that only keeps odd pages odd: no header, no footer. */
  blank: boolean;
  ops: Layered[];
  anchors: AnchorRequest[];
  exclusions: Exclusion[];
  bodyTop: number;
  bodyBottom: number;
}

/** A frame set in part before: the rest of a floating table to begin with, and those known to stand beside text above them. */
interface Given {
  rest?: { table: Table; area: Exclusion; result: FrameResult };
  foreseen?: Map<Table, { top: number; area: Exclusion }>;
}

interface FrameResult {
  height: number;
  ops: Layered[];
  anchors: AnchorRequest[];
  /**
   * For splitting a table row across pages: where the content may be cut
   * (line bottoms), what may not be cut through (floating pictures), and for
   * each op the top of the line it belongs to.
   */
  /**
   * `at` is the cut; `fit` what must be above the page's end (line spacing may
   * hang below). `inside` what is kept in one piece, only a page too low for
   * all of it is a reason to cut.
   */
  marks: { at: number; fit: number; inside?: boolean }[];
  /** Floating pictures, with the top of the paragraph each is anchored in. */
  spans: { top: number; bottom: number; owner: number }[];
  bands: number[];
  /** Where each line starts, empty ones too. */
  starts: number[];
  /** The tables in it, which divide by their own rows and lines. */
  tables: InnerTable[];
  /** What the floating tables of a header or footer keep clear on the page. */
  areas?: Exclusion[];
}

interface Free {
  ranges: Range[];
  clearAt: number;
  /** An object with a tight wrap is in the way. */
  tight: boolean;
}

/**
 * The stretches of [left, right] that text may use between `top` and
 * `bottom`, and where the nearest object blocking it ends. Null when no
 * object is in the way.
 */
function freeRanges(exclusions: Exclusion[], top: number, bottom: number, left: number, right: number): Free | null {
  const active = exclusions
    .filter((e) => e.y0 < bottom - 0.01 && e.y1 > top + 0.01)
    .map((e) => ({ e, span: reach(e, top, bottom) }))
    .filter((entry): entry is { e: Exclusion; span: { x0: number; x1: number } } => entry.span !== null && entry.span.x0 < right && entry.span.x1 > left);
  if (active.length === 0) return null;
  const clearAt = Math.min(...active.map(({ e }) => e.y1));
  const tight = active.some(({ e }) => e.polygon !== undefined);
  if (active.some(({ e }) => e.full)) return { ranges: [], clearAt, tight };
  let ranges: Range[] = [{ from: left, to: right }];
  for (const { e, span } of active) {
    let cutFrom = span.x0;
    let cutTo = span.x1;
    if (e.side === 'left') cutTo = right;
    else if (e.side === 'right') cutFrom = left;
    else if (e.side === 'largest') {
      if (span.x0 - left >= right - span.x1) cutTo = right;
      else cutFrom = left;
    }
    ranges = ranges.flatMap((range) => {
      const out: Range[] = [];
      if (cutFrom > range.from) out.push({ from: range.from, to: Math.min(range.to, cutFrom) });
      if (cutTo < range.to) out.push({ from: Math.max(range.from, cutTo), to: range.to });
      return out;
    });
  }
  return { ranges: ranges.filter((range) => range.to - range.from > 0.01), clearAt, tight };
}

/**
 * Where a line that fits nowhere at `y` is tried next: at the end of what is
 * in its way. Around an object with a tight wrap Word goes down one line's
 * height at a time, so the text goes on up to a line further below it.
 */
function nextTry(y: number, line: Line, { clearAt, tight }: Free): number {
  return tight ? y + Math.max(1, line.height - line.hang) : Math.max(y + 0.01, clearAt);
}

/** A line at `y`: the full one, or as many shorter ones as fit in the free stretches beside what is in its way. */
function setLine(breaker: LineBreaker, full: Attempt, exclusions: Exclusion[], y: number, left: number, width: number): { free: Free | null; placed: Line[] } {
  const free = freeRanges(exclusions, y, y + full.line.height - full.line.hang, left, left + width);
  if (!free) return { free, placed: [breaker.commit(full)] };
  const placed: Line[] = [];
  for (const range of free.ranges) {
    if (breaker.done()) break;
    const attempt = breaker.attempt({ from: range.from - left, to: range.to - left });
    if (attempt) placed.push(breaker.commit(attempt));
  }
  return { free, placed };
}

/** Where lines start and end that keep clear of objects at the column's edges; undefined at an edge they reach. */
function clearOf(free: Free | null, left: number, right: number): [number | undefined, number | undefined] {
  if (!free || free.ranges.length === 0) return [undefined, undefined];
  const from = Math.min(...free.ranges.map((range) => range.from));
  const to = Math.max(...free.ranges.map((range) => range.to));
  return [from > left + 0.01 ? from : undefined, to < right - 0.01 ? to : undefined];
}

/** The area text keeps away from, for an object placed at (x, y). */
function exclusionFor(anchor: Anchor, x: number, y: number): Exclusion {
  const { outset, distance } = anchor;
  if (anchor.polygon) {
    const polygon = anchor.polygon.map((point) => ({ x: x + point.x, y: y + point.y }));
    const xs = polygon.map((point) => point.x);
    const ys = polygon.map((point) => point.y);
    return {
      x0: Math.min(...xs) - distance.left,
      x1: Math.max(...xs) + distance.right,
      y0: Math.min(...ys) - distance.top,
      y1: Math.max(...ys) + distance.bottom,
      side: anchor.wrapSide,
      full: false,
      polygon,
      gap: { left: distance.left, right: distance.right },
    };
  }
  return {
    x0: x - outset.left - distance.left,
    x1: x + anchor.width + outset.right + distance.right,
    y0: y - outset.top - distance.top,
    y1: y + anchor.height + outset.bottom + distance.bottom,
    side: anchor.wrapSide,
    full: anchor.wrap === 'topAndBottom',
  };
}

/** Whether text flows around this object (rather than over or under it). */
function wraps(anchor: Anchor): boolean {
  return anchor.wrap !== 'none';
}

/** Whether an object hangs from its own line rather than from its paragraph or page. */
const hangsFromLine = ({ h, v }: Anchor) => v.from === 'line' || h.from === 'character';

function shiftRequest(request: AnchorRequest, dx: number, dy: number): AnchorRequest {
  return {
    ...request,
    paraTop: request.paraTop + dy,
    lineTop: request.lineTop + dy,
    columnLeft: request.columnLeft + dx,
    fixed: request.fixed && { x: request.fixed.x + dx, y: request.fixed.y + dy },
  };
}

interface CellBox {
  cell: Cell;
  column: number;
  span: number;
  x0: number;
  x1: number;
  frame: FrameResult;
  /** Turned text, set in lines of a given length once the cell's height is known. It has no say in that: `frame` is empty. */
  turned?: (length: number) => FrameResult;
  rowSpan: number;
  /** The rest of a vertically merged cell on a next page. With cell spacing it has no top border there. */
  open?: boolean;
}

interface RowBox {
  boxes: CellBox[];
  height: number;
  /** Its height before a vertically merged cell that ends in it asks for more. */
  least: number;
  /** The least height asked for it, which each part of it on a page gets. */
  floor: number;
  header: boolean;
  /** Border widths the row makes room for above and below its content. */
  above: number;
  below: number;
  /** Its top border where it opens a page, from column to column. */
  top: RowRule[];
  /** The width of its own top border where another row is above. */
  inner: number;
  /** Its upright borders, by the column edge they stand on. */
  upright: { at: number; border: BorderLine }[];
}

/** What a paragraph among floating objects has on one page. */
interface Share {
  lines: number;
  /** It starts here, at the top of the page. */
  opens: boolean;
  /** Its last line here ends in a page break. */
  broken: boolean;
  /** Word asks how many lines may stand alone here. */
  guarded: boolean;
}

/** How a paragraph among floating objects is to be set, once a first try has shown where its lines land. */
interface Terms {
  /** It starts on the next page. */
  over: boolean;
  /** The most lines one of its pages may have, the first being 0. */
  most: { page: number; lines: number } | null;
}

interface RowRule {
  from: number;
  to: number;
  border: BorderLine;
}

/** How many lines from `from` on fit in `room`, and their height; the last one stays with the border below it. */
function linesWithin(lines: Line[], from: number, room: number, foot: number): { fit: number; used: number } {
  let fit = 0;
  let used = 0;
  for (let k = from; k < lines.length; k++) {
    const below = k === lines.length - 1 && foot > 0 ? foot : -lines[k].hang;
    if (used + lines[k].height + below > room + 0.01) break;
    used += lines[k].height;
    fit++;
    if (lines[k].pageBreak) break;
  }
  return { fit, used };
}

/** The fewest of a paragraph's lines that may stand at the foot of a page. */
function leastLines({ keepLines, widowControl }: ParaProps, count: number): number {
  if (keepLines) return count;
  return widowControl === false ? 1 : count > 3 ? 2 : count;
}

/** Whether a paragraph may be set on two pages. */
const parts = (props: ParaProps, count: number): boolean => leastLines(props, count) < count;

const emptyFrame = (): FrameResult => ({ height: 0, ops: [], anchors: [], marks: [], spans: [], bands: [], starts: [], tables: [] });

/** What a cell's margins above and below its text take. */
const padding = ({ cell }: CellBox, margins: CellMargins): number => (cell.margins?.top ?? margins.top ?? 0) + (cell.margins?.bottom ?? margins.bottom ?? 0);

/** What is left of a cell for the next page. It starts at the top there, whatever the cell asks for. Turned text is all on the first. */
const continued = (box: CellBox, cut: Cut, rowSpan: number): CellBox => ({
  ...box,
  cell: { ...box.cell, vAlign: 'top' },
  frame: frameTail(box.frame, cut),
  turned: undefined,
  rowSpan,
  open: box.open || box.rowSpan > 1,
});

/** The shading last drawn in a row, for the cell beside it to go on from. */
interface Ground {
  last?: Extract<DrawOp, { kind: 'rect' }>;
}

/** The paragraph a row begins with, be it in a table inside its first cell. */
function firstParagraph(row: Row | undefined): Paragraph | undefined {
  const block = row?.cells[0]?.blocks[0];
  return block?.kind === 'table' ? firstParagraph(block.rows[0]) : block;
}

/** Room for what a row takes around the text of its cells, points. */
const TALL_ROW_MARGIN = 40;

/** Whether two tables float in the very same place. */
const samePlace = (one: Table, other: Table): boolean => one.props.float !== undefined && JSON.stringify(one.props.float) === JSON.stringify(other.props.float);

const heightOf = ({ rows }: RowLayout) => rows.reduce((sum, row) => sum + row.height, 0);

type Float = NonNullable<Table['props']['float']>;

const thicknessOf = (border: BorderLine | null | undefined) => (border ? thickness(border) : 0);

/**
 * A vertically merged cell being passed on a page. It is only drawn once its
 * last row is, or the page ends: until then its height is not known.
 */
interface HeldCell {
  box: CellBox;
  /** The row of the table it ends in. */
  end: number;
  /** The top of that first row, and what its border takes there. */
  y: number;
  above: number;
  /** Where its operations go among those of the page, to keep the reading order. */
  at: number;
}

/** A table inside a cell, over what height it stands, and what of it fits in `limit`. */
interface InnerTable {
  top: number;
  bottom: number;
  /** Set for a floating one: the top of the text it is anchored in. What it leaves for the next page has the text from there on in it. */
  owner?: number;
  divide: (limit: number, anywhere: boolean) => { head: FrameResult; tail: FrameResult } | null;
}

/** Where a frame is cut, how tall the part above is, and the table it goes through. */
interface Cut {
  cut: number;
  height: number;
  through?: { table: InnerTable; head: FrameResult; tail: FrameResult };
}

/** What rows are set on: a page, or the inside of a cell. */
interface Sheet {
  readonly ops: Layered[];
  readonly anchors: AnchorRequest[];
  readonly top: number;
  y: number;
}

interface RowLayout {
  rows: RowBox[];
  edges: number[];
  margins: CellMargins;
  /** The border below one row of the table and above another; below the last on a page without that. */
  between: (upper: number, lower?: number) => RowRule[];
}

/**
 * The deepest cut through a frame within `limit` that splits no line. A
 * floating picture stays with the paragraph it is anchored in, so a cut
 * after that paragraph must leave room for the whole picture above the
 * page's end. Returns where to cut and how tall the part above it is.
 */
function cutFrame(frame: FrameResult, limit: number, anywhere = false): Cut {
  if (frame.height <= limit + 0.01) return { cut: frame.height, height: frame.height };
  let best = { cut: 0, height: 0 };
  for (const { at, fit, inside } of frame.marks) {
    if (inside && !anywhere) continue;
    if (fit > limit + 0.01 || at <= best.cut) continue;
    const pictures = frame.spans.filter((span) => span.owner < at - 0.01).map((span) => span.bottom);
    if (Math.max(fit, ...pictures) > limit + 0.01) continue;
    best = { cut: at, height: Math.max(at, ...pictures) };
  }
  // The table that does not fit, where all above it does.
  // A floating one waits until the text it is anchored in is reached, and
  // stays by itself where it fits and none of that text does.
  const table =
    frame.tables.find((table) => Math.max(table.top, tableOwner(table)) <= limit && table.bottom > limit + 0.01 && table.bottom > best.cut) ??
    frame.tables.findLast((table) => table.owner !== undefined && table.owner >= best.cut - 0.01 && Math.max(table.owner, table.bottom) <= limit);
  const divided = table?.divide(limit - table.top, anywhere);
  if (table && divided) {
    const cut = table.top + divided.head.height;
    return { cut, height: cut, through: { table, ...divided } };
  }
  return best;
}

/** Which paragraph an object belongs to decides the part it goes with. */
const tableOwner = (table: InnerTable) => table.owner ?? table.top;

const loweredTable = (table: InnerTable, dy: number): InnerTable => ({ ...table, top: table.top + dy, bottom: table.bottom + dy, owner: table.owner === undefined ? undefined : table.owner + dy });

const requestOwner = (request: AnchorRequest) => request.paraTop;

/** What of a frame lies above `cut`: its lines, and the objects anchored in them. */
function frameHead(frame: FrameResult, cut: Cut): FrameResult {
  if (cut.through) {
    const { table, head } = cut.through;
    const owner = tableOwner(table);
    const above = frameHead(frame, { cut: owner, height: owner });
    return stacked(above, head, table.top);
  }
  const keep = frame.ops.map((_, index) => (frame.bands[index] ?? 0) < cut.cut - 0.01);
  return {
    height: cut.height,
    ops: frame.ops.filter((_, index) => keep[index]),
    bands: frame.bands.filter((_, index) => keep[index]),
    anchors: frame.anchors.filter((request) => requestOwner(request) < cut.cut - 0.01),
    marks: frame.marks.filter((mark) => mark.at <= cut.cut + 0.01),
    spans: frame.spans.filter((span) => span.owner < cut.cut - 0.01),
    starts: frame.starts.filter((start) => start < cut.cut - 0.01),
    tables: frame.tables.filter((table) => tableOwner(table) < cut.cut - 0.01),
  };
}

/**
 * What of a frame lies below `cut`, moved up so its first line starts at the
 * top: lines pushed below a picture that stayed behind rise with the rest.
 */
function frameTail(frame: FrameResult, cut: Cut): FrameResult {
  if (cut.through) {
    const { table, tail } = cut.through;
    if (table.owner !== undefined) return tail;
    return stacked(tail, frameBelow(frame, table.bottom, table.bottom), tail.height);
  }
  const anchors = frame.anchors.filter((request) => requestOwner(request) >= cut.cut - 0.01);
  const tops = [
    ...frame.starts.filter((start) => start >= cut.cut - 0.01),
    ...anchors.map((request) => Math.min(request.paraTop, request.fixed?.y ?? request.paraTop)),
    ...frame.tables.filter((table) => tableOwner(table) >= cut.cut - 0.01).map((table) => table.top),
  ];
  return frameBelow(frame, cut.cut, tops.length > 0 ? Math.min(...tops) : cut.cut);
}

/** What of a frame lies below `cut`, with `shift` as its new top. */
function frameBelow(frame: FrameResult, cut: number, shift: number): FrameResult {
  const keep = frame.ops.map((_, index) => (frame.bands[index] ?? 0) >= cut - 0.01);
  return {
    height: Math.max(0, frame.height - shift),
    ops: frame.ops.filter((_, index) => keep[index]).map((layered) => moved(layered, 0, -shift)),
    bands: frame.bands.filter((_, index) => keep[index]).map((band) => band - shift),
    anchors: frame.anchors.filter((request) => requestOwner(request) >= cut - 0.01).map((request) => shiftRequest(request, 0, -shift)),
    marks: frame.marks.filter((mark) => mark.at > cut + 0.01).map((mark) => ({ ...mark, at: mark.at - shift, fit: mark.fit - shift })),
    spans: frame.spans
      .filter((span) => span.owner >= cut - 0.01)
      .map((span) => ({ top: span.top - shift, bottom: span.bottom - shift, owner: span.owner - shift })),
    starts: frame.starts.filter((start) => start >= cut - 0.01).map((start) => start - shift),
    tables: frame.tables.filter((table) => tableOwner(table) >= cut - 0.01).map((table) => loweredTable(table, -shift)),
  };
}

/** One frame with another below it, from `top` down. */
function stacked(upper: FrameResult, lower: FrameResult, top: number): FrameResult {
  const below = frameBelow(lower, -Infinity, -top);
  return {
    height: Math.max(upper.height, top + lower.height),
    ops: [...upper.ops, ...below.ops],
    bands: [...upper.bands, ...below.bands],
    anchors: [...upper.anchors, ...below.anchors],
    marks: [...upper.marks, ...below.marks],
    spans: [...upper.spans, ...below.spans],
    starts: [...upper.starts, ...below.starts],
    tables: [...upper.tables, ...below.tables],
  };
}


function translate(op: DrawOp, dx: number, dy: number): DrawOp {
  switch (op.kind) {
    case 'text':
    case 'rect':
    case 'image':
    case 'link':
    case 'bookmark':
      return { ...op, x: op.x + dx, y: op.y + dy };
    case 'line':
      return { ...op, x1: op.x1 + dx, x2: op.x2 + dx, y1: op.y1 + dy, y2: op.y2 + dy };
    case 'path':
      return { ...op, d: translatePath(op.d, dx, dy) };
  }
}

/** A drawn thing moved, with whatever plane it is drawn in. */
function moved(layered: Layered, dx: number, dy: number): Layered {
  if (layered.turn) return { ...layered, turn: withinTurn([1, 0, 0, 1, dx, dy], layered.turn) };
  const { clip } = layered;
  return { ...layered, op: translate(layered.op, dx, dy), clip: clip && { top: clip.top + dy, bottom: clip.bottom + dy } };
}

function translatePath(d: string, dx: number, dy: number): string {
  // Paths are built from absolute M/L/C/Z commands with x,y pairs.
  return d.replace(/(-?\d+(?:\.\d+)?),(-?\d+(?:\.\d+)?)/g, (_, x: string, y: string) => `${(+x + dx).toFixed(3)},${(+y + dy).toFixed(3)}`);
}

export class Typesetter {
  readonly pages: PageState[] = [];
  private page!: PageState;
  private y = 0;
  private pageNumberCounter = 0;
  /** The section being set: the next page is its page. */
  private flowing: { section: Section; index: number } | null = null;
  /** Heights of headers and footers, by the width they are set to. */
  private readonly chromeHeights = new Map<Block[], Map<number, number>>();
  /** The previous paragraph in the flow, for the space between it and the next. */
  private previous: { after: number } | null = null;
  private pendingPageBreak = false;
  /** Inside a run of blocks kept together that is taller than a page: it breaks where it must. */
  private adrift = false;
  /** Floating tables standing beside text set before them: the page is set again around them. */
  private readonly foreseen = new Map<Table, Foreseen>();
  /** Those whose page changed when it was: they only have text after them beside them. */
  private readonly unforeseen = new Set<Table>();
  /** Where the last floating table ends, what text keeps clear of around it, and the room it left. */
  private lastFloat: { end: number; area: Exclusion; room: number } | null = null;
  /** The page to set again. */
  private again: number | null = null;

  private readonly context: LayoutContext;

  constructor(context: LayoutContext) {
    this.context = context;
  }

  get doc() {
    return this.context.doc;
  }

  /* ------------------------------------------------------------ pages */

  private newPage(section: Section, sectionIndex: number, firstOfSection: boolean) {
    const restart = firstOfSection && section.pageNumberStart !== undefined;
    const last = this.pageNumberCounter;
    this.pageNumberCounter = restart ? section.pageNumberStart! : last + 1;
    if (firstOfSection && this.pages.length > 0) {
      const odd = this.pageNumberCounter % 2 !== 0;
      const wrongSide = (section.type === 'oddPage' && !odd) || (section.type === 'evenPage' && odd);
      if (wrongSide) this.pageNumberCounter++;
      // The side a page falls on is kept with a blank sheet. Measured: a
      // number set by hand moves without one, unless even pages differ.
      const blank = this.doc.settings.evenAndOdd ? (this.pageNumberCounter - last) % 2 === 0 : wrongSide && !restart;
      if (blank) this.addPage(section, sectionIndex, false, true);
    }
    this.addPage(section, sectionIndex, firstOfSection, false);
  }

  private addPage(section: Section, sectionIndex: number, firstOfSection: boolean, blank: boolean) {
    const page: PageState = {
      index: this.pages.length,
      section,
      sectionIndex,
      number: this.pageNumberCounter,
      firstOfSection,
      blank,
      ops: [],
      anchors: [],
      exclusions: [],
      bodyTop: section.margins.top,
      bodyBottom: section.height - section.margins.bottom,
    };
    // A header or footer taller than its margin pushes the text away.
    if (!section.exactTop) page.bodyTop = Math.max(page.bodyTop, section.margins.header + this.chromeHeight(page, section.headers));
    if (!section.exactBottom) page.bodyBottom = Math.min(page.bodyBottom, section.height - section.margins.footer - this.chromeHeight(page, section.footers));
    for (const [part, foot] of [
      [section.headers, false],
      [section.footers, true],
    ] as const) {
      if (!this.chrome(page, part)?.some((block) => block.kind === 'table' && block.props.float)) continue;
      const { frame, top } = this.chromeFrame(page, part, foot, { pageNumber: page.number })!;
      for (const area of frame.areas ?? []) page.exclusions.push({ ...area, x0: area.x0 + section.margins.left, x1: area.x1 + section.margins.left, y0: area.y0 + top, y1: area.y1 + top });
    }
    this.pages.push(page);
    this.page = page;
    this.foresee();
    this.y = page.bodyTop;
    this.previous = null;
    this.pendingPageBreak = false;
  }

  /** The header or footer a page shows, out of its section's set. */
  private chrome(page: PageState, set: Section['headers']): Block[] | undefined {
    if (page.blank) return undefined;
    if (page.firstOfSection && page.section.titlePage) return set.first;
    if (this.doc.settings.evenAndOdd && page.number % 2 === 0) return set.even;
    return set.default;
  }

  /** What a page has for a header or footer (`foot`), and where on it that starts. */
  private chromeFrame(page: PageState, set: Section['headers'], foot: boolean, extra: Partial<LayoutContext>): { frame: FrameResult; top: number } | null {
    const blocks = this.chrome(page, set);
    if (!blocks) return null;
    const { width, height, margins } = page.section;
    const inner = width - margins.left - margins.right;
    // Word stacks the footer upward from its distance to the page edge.
    const top = foot ? height - margins.footer - this.chromeHeight(page, set) : margins.header;
    const down = { page: { from: -top, to: height - top }, margin: { from: page.bodyTop - top, to: page.bodyBottom - top } };
    const reach = { page: { from: -margins.left, to: width - margins.left }, margin: { from: 0, to: inner }, down };
    const frame = this.frame(blocks, inner, { ...extra, reach });
    return { frame, top: foot ? height - margins.footer - frame.height : top };
  }

  private chromeHeight(page: PageState, set: Section['headers']): number {
    const blocks = this.chrome(page, set);
    if (!blocks) return 0;
    const width = page.section.width - page.section.margins.left - page.section.margins.right;
    const heights = this.chromeHeights.get(blocks) ?? new Map<number, number>();
    this.chromeHeights.set(blocks, heights);
    let height = heights.get(width);
    if (height === undefined) {
      // Where its floating tables stand hardly matters to it, if only they are not in line.
      const all = { from: 0, to: page.section.height };
      height = this.frame(blocks, width, { pageNumber: page.number, reach: { page: { from: 0, to: page.section.width }, margin: { from: 0, to: width }, down: { page: all, margin: all } } }).height;
      heights.set(width, height);
    }
    return height;
  }

  private atPageTop(): boolean {
    return this.y <= this.page.bodyTop + 0.01;
  }

  run(): void {
    this.doc.sections.forEach((section, sectionIndex) => {
      const continuous = section.type === 'continuous' && this.pages.length > 0;
      this.flowing = { section, index: sectionIndex };
      if (!continuous) this.newPage(section, sectionIndex, true);
      // Numbering that starts over in mid-page counts from this page, but
      // shows from the next one on: the page belongs to the section before.
      else if (section.pageNumberStart !== undefined) this.pageNumberCounter = section.pageNumberStart;
      this.flowBlocks(section.blocks, section.margins.left, section.width - section.margins.left - section.margins.right);
    });
    if (this.pages.length === 0 && this.doc.sections[0]) this.newPage(this.doc.sections[0], 0, true);
  }

  private breakPage() {
    const { section, index } = this.flowing ?? { section: this.page.section, index: this.page.sectionIndex };
    this.newPage(section, index, false);
  }

  /* ---------------------------------------------------------- blocks */

  private flowBlocks(blocks: Block[], left: number, width: number) {
    const places: Place[] = [];
    for (let index = 0; index < blocks.length; index++) {
      const block = blocks[index];
      places[index] = this.place();
      if (this.pendingPageBreak) this.breakPage();
      if (block.kind === 'paragraph') this.flowParagraph(block, blocks, index, left, width);
      else this.flowTable(block, left, width, blocks, index);
      if (this.again === null) continue;

      // The block before the first one to start on that page may reach into it.
      const first = places.findIndex((place, at) => at <= index && place.page.index >= this.again!);
      index = Math.max(0, first - 1);
      // What stood further on is placed anew as well.
      for (const [table, { page }] of this.foreseen) if (page > this.again) this.foreseen.delete(table);
      this.goBack(places[index]);
      this.again = null;
      index--;
    }
  }

  private place(): Place {
    const { page, y, previous, pendingPageBreak, adrift } = this;
    return { pages: this.pages.length, page, ops: page.ops.length, anchors: page.anchors.length, exclusions: [...page.exclusions], y, counter: this.pageNumberCounter, previous, pendingPageBreak, adrift };
  }

  private goBack(place: Place) {
    const { page, y, previous, pendingPageBreak, adrift } = place;
    this.pages.length = place.pages;
    page.ops.length = place.ops;
    page.anchors.length = place.anchors;
    page.exclusions = [...place.exclusions];
    Object.assign(this, { page, y, previous, pendingPageBreak, adrift });
    this.pageNumberCounter = place.counter;
    this.foresee();
  }

  /** Clears the way for the tables known to land on this page. */
  private foresee() {
    const { index, exclusions } = this.page;
    for (const { page, area } of this.foreseen.values()) if (page === index && !exclusions.includes(area)) exclusions.push(area);
  }

  /**
   * Space above a paragraph. Word does not add the previous paragraph's space
   * after to this one's space before — it uses the larger of the two (the
   * after is already in y, so only the excess is added here). Measured: a
   * 2pt space-before after an 8pt space-after leaves exactly 8pt.
   */
  private spaceBefore(paragraph: Paragraph): number {
    const props = paragraph.props;
    const before = props.beforeAuto ? 14 : (props.before ?? 0);
    return Math.max(0, before - (this.previous?.after ?? 0));
  }

  private spaceAfter({ props }: Paragraph): number {
    return props.afterAuto ? 14 : (props.after ?? 0);
  }

  private flowParagraph(paragraph: Paragraph, siblings: Block[], index: number, left: number, width: number) {
    const props = paragraph.props;
    const next = siblings[index + 1];

    if (props.pageBreakBefore && !this.atPageTop()) this.breakPage();

    const items = itemsOf(paragraph, { ...this.context, pageNumber: this.page.number });
    const lines = breakLines(paragraph, items, width, this.context);

    let before = this.spaceBefore(paragraph);
    // Word drops the space above a paragraph that starts a page.
    if (this.atPageTop()) before = 0;
    const after = this.spaceAfter(paragraph);
    const newBox = () => new ParagraphBox(paragraph, siblings[index - 1], next, after);

    /* ---------------------------------------------- keep with next */
    if (!props.keepNext) this.adrift = false;
    else if (!this.adrift) {
      const holds = () => this.startsWithin(siblings, index, width, this.page.bodyBottom - this.y, this.atPageTop() ? Infinity : this.previous?.after);
      if (!this.atPageTop() && !holds()) {
        this.breakPage();
        before = 0;
      }
      this.adrift = this.atPageTop() && !holds();
    }

    // Around floating objects lines are set one at a time, each where it fits.
    const obstructed = () => this.page.exclusions.some((e) => e.y1 > this.y);
    const from = this.place();
    const goAround = () => this.flowAround(paragraph, siblings, index, left, width, before, after, newBox);
    if (obstructed() || items.some((item) => item.t === 'anchor' && wraps(item.anchor))) {
      goAround();
      return;
    }

    // Where the paragraph starts on the page being filled: a floating object
    // anchored in a line that ran over to the next page is placed from there.
    // Its own space above is not part of it. Measured.
    let paraTop = this.y;
    let paraPage: PageState | undefined;
    let opensPage = this.atPageTop();
    let start = this.y;
    const box = newBox();
    this.y = box.open(start, before, opensPage);

    /* -------------------------------------- lines, page by page */
    const widow = props.widowControl !== false;
    let lineIndex = 0;
    /** Leaves the page with the paragraph half set. */
    const turnPage = () => {
      box.close(this.y, false, left, width, this.page.ops);
      this.breakPage();
      box.resume(this.y);
    };

    while (lineIndex < lines.length) {
      // The page it goes on to may have objects standing already.
      if (lineIndex > 0 && obstructed()) break;
      const room = this.page.bodyBottom - this.y;
      let { fit } = linesWithin(lines, lineIndex, room, box.foot);
      const remaining = lines.length - lineIndex;
      // Since Word 2013 a paragraph whose next one does not fit sends only its
      // last lines over to it.
      if (props.keepNext && !this.adrift && this.doc.settings.compatibility >= 15 && fit === remaining && parts(props, remaining)) {
        const { used } = linesWithin(lines, lineIndex, room, box.foot);
        const broken = lines.some((line) => line.pageBreak);
        if (!broken && !this.startsWithin(siblings, index + 1, width, room - used - box.foot - after, after)) fit -= widow ? 2 : 1;
      }
      if (fit < remaining && !lines[lineIndex + Math.max(0, fit - 1)]?.pageBreak) {
        if (props.keepLines && lineIndex === 0 && !opensPage) fit = 0;
        else if (widow) {
          // Orphan: never leave only the first line behind.
          if (lineIndex === 0 && fit === 1 && remaining > 1) fit = 0;
          // Widow: never send only the last line ahead.
          if (remaining - fit === 1 && fit >= 2) fit -= 1;
          else if (remaining - fit === 1 && fit === 1 && lineIndex > 0) fit = 0;
          // Pulling a line back for the widow can leave the first line alone
          // at the foot of the page; then the whole paragraph moves.
          if (lineIndex === 0 && fit === 1 && remaining > 1) fit = 0;
        }
      }

      if (fit === 0) {
        if (lineIndex === 0 ? opensPage : this.atPageTop()) fit = 1; // Taller than a page: place it anyway.
        else {
          if (lineIndex > 0) turnPage();
          else {
            this.breakPage();
            if (obstructed()) break;
            opensPage = true;
            start = this.y;
            this.y = box.open(start, 0, true);
          }
          continue;
        }
      }

      for (let k = 0; k < fit; k++) {
        const line = lines[lineIndex];
        if (lineIndex === 0) this.context.onParagraph?.(paragraph, this.page.index, this.y, lines.map((l) => l.height));
        if (this.page !== paraPage) {
          paraTop = lineIndex === 0 ? start : this.y;
          paraPage = this.page;
        }
        this.drawLine(line, paragraph, left, width, this.y, this.page.ops, this.page.anchors, paraTop, lineIndex === 0);
        this.y += line.height;
        lineIndex++;
        if (line.pageBreak) {
          if (lineIndex < lines.length) turnPage();
          else this.pendingPageBreak = true;
          break;
        }
      }

      if (lineIndex < lines.length && !this.pendingPageBreak && !lines[lineIndex - 1]?.pageBreak) turnPage();
    }

    if (lineIndex < lines.length) {
      this.goBack(from);
      goAround();
      return;
    }

    box.close(this.y, true, left, width, this.page.ops);
    this.y += box.foot + after;
    this.previous = { after };
  }

  /**
   * A paragraph among floating objects, set again where Word would not leave
   * its lines as they fall. How many go on to the next page shows only there:
   * they are broken anew at the width they find. Measured: of 32 words the
   * last two lines beside a table made a single one below, and Word sent a
   * line more over.
   */
  private flowAround(paragraph: Paragraph, siblings: Block[], index: number, left: number, width: number, before: number, after: number, newBox: () => ParagraphBox) {
    const { props } = paragraph;
    const from = this.place();
    const widow = props.widowControl !== false;
    const terms: Terms = { over: false, most: null };
    for (;;) {
      const shares = this.flowWrapped(paragraph, left, width, before, after, newBox(), terms);
      const [first] = shares;
      const last = shares[shares.length - 1];
      const previous = shares[shares.length - 2];
      const pulls = previous && widow && !terms.most && last.lines === 1 && previous.guarded && !previous.broken;
      const alone = widow && first.guarded && first.lines - (pulls && previous === first ? 1 : 0) <= 1;
      if (previous && !terms.over && !first.opens && !first.broken && (props.keepLines || alone)) Object.assign(terms, { over: true, most: null });
      else if (pulls && previous.lines > 1) terms.most = { page: shares.length - 2, lines: previous.lines - 1 };
      else if (!terms.most && this.sendsOver(paragraph, siblings, index, width, shares, after)) terms.most = { page: shares.length - 1, lines: last.lines - (widow ? 2 : 1) };
      else return;
      this.goBack(from);
    }
  }

  /** Whether the last lines of a paragraph just set go over to the page the next one starts on. */
  private sendsOver({ props }: Paragraph, siblings: Block[], index: number, width: number, shares: Share[], after: number): boolean {
    if (!props.keepNext || this.adrift || this.doc.settings.compatibility < 15 || shares.some((share) => share.broken)) return false;
    return parts(props, shares[shares.length - 1].lines) && !this.startsWithin(siblings, index + 1, width, this.page.bodyBottom - this.y, after);
  }

  /** Floating objects the text of a column has not got past at `y`, but for a paragraph's `own`. */
  private standing(y: number, left: number, width: number, own: Exclusion[] = []): boolean {
    return this.page.exclusions.some((e) => e.y1 > y + 0.01 && e.x0 < left + width && e.x1 > left && !own.includes(e));
  }

  /**
   * What a line at `y` must have below it on its page: the border under the
   * last one, or less than nothing where spacing may hang over. Before Word
   * 2013 nothing hangs over beside a floating object, and the last line needs
   * the space after its paragraph as well. Measured.
   */
  private below({ line, next, rest }: Attempt, items: Item[], y: number, left: number, width: number, foot: number, after: number): number {
    const last = next >= items.length && !rest;
    if (this.doc.settings.compatibility < 15 && this.standing(y, left, width)) return last ? foot + after : 0;
    return last && foot > 0 ? foot : -line.hang;
  }

  /**
   * A paragraph's lines from `y` on beside the objects on this page: how many
   * fit, what they take, and how many there are with those left for the next
   * page, of which it counts no more than two.
   */
  private linesBeside(paragraph: Paragraph, items: Item[], y: number, left: number, width: number, foot: number, after: number): { fit: number; used: number; count: number; broken: boolean; guarded: boolean } {
    const breaker = new LineBreaker(paragraph, items, width, this.context);
    const top = y;
    let fit = 0;
    let guarded = true;
    while (!breaker.done()) {
      const full = breaker.attempt()!;
      const below = this.below(full, items, y, left, width, foot, after);
      if (y + full.line.height + below > this.page.bodyBottom + 0.01) break;
      const { free, placed } = setLine(breaker, full, this.page.exclusions, y, left, width);
      if (placed.length === 0) {
        y = nextTry(y, full.line, free!);
        continue;
      }
      guarded = this.doc.settings.compatibility >= 15 || !this.standing(y, left, width);
      y += Math.max(...placed.map((line) => line.height));
      fit++;
      if (placed.some((line) => line.pageBreak)) return { fit, used: y - top, count: fit, broken: true, guarded };
    }
    let count = fit;
    while (!breaker.done() && count < fit + 2) {
      breaker.commit(breaker.attempt()!);
      count++;
    }
    return { fit, used: y - top, count, broken: false, guarded };
  }

  /**
   * A paragraph among floating objects that text wraps around. Each line is
   * tried at the full width first; where an object is in the way, it goes in
   * the free stretches beside it — left, then right, on the same line, as
   * Word does — or, when not even its first word fits there, below it. The
   * objects of the paragraph itself are in place before its first line is.
   * Returns what each page got of it.
   */
  private flowWrapped(paragraph: Paragraph, left: number, width: number, before: number, after: number, box: ParagraphBox, { over, most }: Terms): Share[] {
    const props = paragraph.props;
    if (over) {
      this.breakPage();
      before = 0;
    }
    const items = itemsOf(paragraph, { ...this.context, pageNumber: this.page.number });

    // Word keeps a wrapped object on its page: one that would run past the
    // bottom margin is pulled up to it, or where it would then stand beside
    // the paragraph's first line, the paragraph moves to the next page with
    // it. Measured: with 11.5pt lines, a picture 12pt above the margin's edge
    // was pulled up beside the second line; one 11.4pt above moved. Before
    // Word 2013 only the edge of the paper holds it.
    const modern = this.doc.settings.compatibility >= 15;
    const firstLine = new LineBreaker(paragraph, items, width, this.context).attempt()?.line.height ?? 0;
    const pulledUp = (anchor: Anchor) => (modern ? this.page.bodyBottom : this.page.section.height) - anchor.height;
    if (modern && !this.atPageTop()) {
      for (const item of items) {
        if (item.t !== 'anchor' || !wraps(item.anchor)) continue;
        const { v, height } = item.anchor;
        if (v.from !== 'paragraph' && v.from !== 'line') continue;
        if (this.y + (v.offset ?? 0) + height <= this.page.bodyBottom + 0.01) continue;
        if (v.from === 'paragraph' && pulledUp(item.anchor) >= this.y + before + firstLine - 0.01) continue;
        this.breakPage();
        before = 0;
        break;
      }
    }

    // Pushed down by an object, a paragraph has its space above there too,
    // even one that had none at the top of its page.
    const again = this.atPageTop() ? (props.beforeAuto ? 14 : (props.before ?? 0)) : before;
    let paraTop = this.y;
    let paraPage = this.page;
    let started = false;
    /** Room above the first line: the space before the paragraph and its top border. */
    let head = 0;
    const open = () => {
      const from = this.y;
      this.y = box.open(from, before, this.atPageTop());
      head = this.y - from;
    };
    open();
    const breaker = new LineBreaker(paragraph, items, width, this.context);
    const shares: Share[] = [];
    let share: Share | null = null;

    let held = new Map<Anchor, { at: { x: number; y: number }; area: Exclusion }>();
    const hold = (anchor: Anchor, lineTop: number) => {
      const at = this.anchorPosition({ anchor, paraTop, lineTop, columnLeft: left }, this.page.section);
      if (anchor.v.from === 'paragraph' && pulledUp(anchor) >= (modern ? paraTop + before + firstLine - 0.01 : 0)) at.y = Math.min(at.y, pulledUp(anchor));
      const area = exclusionFor(anchor, at.x, at.y);
      held.set(anchor, { at, area });
      this.page.exclusions.push(area);
    };
    const holdAll = () => {
      for (const item of items) if (item.t === 'anchor' && wraps(item.anchor) && !hangsFromLine(item.anchor)) hold(item.anchor, paraTop);
    };
    const letGo = () => {
      const areas = new Set([...held.values()].map((entry) => entry.area));
      paraPage.exclusions = paraPage.exclusions.filter((area) => !areas.has(area));
      held = new Map();
    };
    holdAll();

    while (!breaker.done()) {
      const full = breaker.attempt()!;
      const below = this.below(full, items, this.y, left, width, box.foot, after);
      const enough = share !== null && most?.page === shares.length - 1 && share.lines >= most.lines;
      if (enough || (this.y + full.line.height + below > this.page.bodyBottom + 0.01 && this.y - (started ? 0 : head) > this.page.bodyTop + 0.01)) {
        share = null;
        if (started) box.close(this.y, false, left, width, this.page.ops);
        this.breakPage();
        if (started) box.resume(this.y);
        else {
          letGo();
          paraTop = this.y;
          paraPage = this.page;
          before = 0;
          open();
          holdAll();
        }
        continue;
      }

      const lineTop = started ? this.y : this.y - head;
      for (const { item } of full.line.placed) if (item.t === 'anchor' && wraps(item.anchor) && !held.has(item.anchor)) hold(item.anchor, lineTop);

      const { free, placed } = setLine(breaker, full, this.page.exclusions, this.y, left, width);
      if (placed.length === 0) {
        // Nothing fits beside the object: continue below it.
        this.y = nextTry(this.y, full.line, free!);
        if (!started) {
          if (free!.tight) this.y -= head;
          else before = again;
          open();
        }
        continue;
      }

      if (!share) shares.push((share = { lines: 0, opens: !started && this.y - head <= this.page.bodyTop + 0.01, broken: false, guarded: true }));
      share.lines++;
      share.broken = placed.some((line) => line.pageBreak);
      share.guarded = modern || !this.standing(this.y, left, width, [...held.values()].map(({ area }) => area));
      box.lane(this.y, ...clearOf(free, left, left + width));
      if (!started) {
        started = true;
        this.context.onParagraph?.(paragraph, this.page.index, this.y, [full.line.height]);
      }
      if (this.page !== paraPage) {
        paraTop = this.y;
        paraPage = this.page;
      }
      for (const line of placed) {
        const count = this.page.anchors.length;
        this.drawLine(line, paragraph, left, width, this.y, this.page.ops, this.page.anchors, paraTop);
        for (const request of this.page.anchors.slice(count)) {
          if (!wraps(request.anchor)) continue;
          const known = held.get(request.anchor);
          if (known && this.page.exclusions.includes(known.area)) {
            request.fixed = known.at;
            continue;
          }
          // Its line ran over to this page, and the object with it.
          if (known) for (const page of this.pages) page.exclusions = page.exclusions.filter((area) => area !== known.area);
          const { x, y } = this.anchorPosition(request, this.page.section);
          this.page.exclusions.push(exclusionFor(request.anchor, x, y));
        }
      }
      this.y += Math.max(...placed.map((line) => line.height));

      if (share.broken) {
        share = null;
        if (breaker.done()) this.pendingPageBreak = true;
        else {
          box.close(this.y, false, left, width, this.page.ops);
          this.breakPage();
          box.resume(this.y);
        }
      }
    }

    box.close(this.y, true, left, width, this.page.ops);
    this.y += box.foot + after;
    this.previous = { after };
    return shares;
  }

  /**
   * Whether Word would start a block with `room` left on the page: with as
   * much of it as may stand alone at the foot of a page and, where it is kept
   * with the next block, with the start of that one too, and so on. `after`
   * is the space the block above leaves below itself.
   */
  private startsWithin(blocks: Block[], index: number, width: number, room: number, after = 0): boolean {
    const block = blocks[index];
    if (!block) return true;
    // What starts a page of its own does not take the block above along.
    if (block.kind === 'table') {
      if (this.startsPage(block, 0)) return true;
      const layout = this.layoutRows(block, 0, width, { ...this.context, pageNumber: this.page.number });
      return this.tableStartsWithin(block, layout, room, blocks, index, width);
    }
    const { props } = block;
    if (props.pageBreakBefore) return true;
    const items = itemsOf(block, { ...this.context, pageNumber: this.page.number });
    const own = this.spaceAfter(block);
    const box = new ParagraphBox(block, blocks[index - 1], blocks[index + 1], own);
    const top = box.open(0, Math.max(0, (props.beforeAuto ? 14 : (props.before ?? 0)) - after), false);
    const left = this.page.section.margins.left;
    const y = this.page.bodyBottom - room + top;
    if (this.standing(y, left, width) && !items.some((item) => item.t === 'anchor' && wraps(item.anchor))) {
      const { fit, used, count, broken, guarded } = this.linesBeside(block, items, y, left, width, box.foot, own);
      if (broken) return true;
      if (fit < count) return fit >= leastLines(guarded ? props : { ...props, widowControl: false }, count);
      if (!props.keepNext || this.startsWithin(blocks, index + 1, width, room - top - used - box.foot - own, own)) return true;
      return this.doc.settings.compatibility >= 15 && parts(props, count);
    }
    const lines = breakLines(block, items, width, this.context);
    const { fit, used } = linesWithin(lines, 0, room - top, box.foot);
    if (fit > 0 && lines[fit - 1].pageBreak) return true;
    if (fit < lines.length) return fit >= leastLines(props, lines.length);
    if (!props.keepNext || this.startsWithin(blocks, index + 1, width, room - top - used - box.foot - own, own)) return true;
    return this.doc.settings.compatibility >= 15 && parts(props, lines.length);
  }

  /** The same for a table. Since Word 2013 header rows take the first row after them along. */
  private tableStartsWithin(table: Table, layout: RowLayout, room: number, blocks: Block[], index: number, width: number, joined = false): boolean {
    const { float } = table.props;
    if (float && !joined) {
      const modern = this.doc.settings.compatibility >= 15;
      const y = this.page.bodyBottom - room;
      const top = this.standsAt(table, layout, y, room);
      // One that would go up from its text only does with all of it: else both
      // go on to the next page. Placed by the page or its margins it is split
      // before Word 2013. Measured.
      if ((modern || this.placedByText(float)) && top < y - 0.01 && this.heightWith(table, layout, blocks, index, width) > room + 0.01) return false;
      if (modern || this.placedByText(float)) room = Math.min(room, this.page.bodyBottom - top);
    }
    let first = 0;
    if (this.doc.settings.compatibility >= 15) while (layout.rows[first]?.header) room -= layout.rows[first++].height;
    return room > -0.01 && this.rowStartsWithin(table, layout, first, room, blocks, index, width);
  }

  /** How much of a table stands on its first page, with `room` left there. */
  private partWithin(table: Table, layout: RowLayout, room: number): number {
    let height = 0;
    for (const [index, row] of layout.rows.entries()) {
      const free = room - height - this.closing(table, index);
      if (row.height > free + 0.01) {
        const part = this.maySplit(table, index) ? this.splitRow(row, free, layout.margins) : null;
        // Where it leaves none of its text on this page, the first row is whole.
        height += part?.head.height ?? (index === 0 ? row.height : 0);
        break;
      }
      height += row.height;
    }
    return height;
  }

  /** Where a floating table goes that is anchored at `y`, by as much of it as fits in the `room` below that. */
  private standsAt(table: Table, layout: RowLayout, y: number, room: number): number {
    const down = { page: { from: 0, to: this.page.section.height }, margin: { from: this.page.bodyTop, to: this.page.bodyBottom } };
    return this.floatTop(table.props.float!, this.partWithin(table, layout, room), y, down);
  }

  /** How high a floating table is with those that go on where it ends. */
  private heightWith(table: Table, layout: RowLayout, blocks: Block[], index: number, width: number): number {
    const next = blocks[index + 1];
    const height = heightOf(layout);
    if (next?.kind !== 'table' || !samePlace(table, next)) return height;
    return height + this.heightWith(next, this.layoutRows(next, 0, width, { ...this.context, pageNumber: this.page.number }), blocks, index + 1, width);
  }

  /** The same for a row, and the rows it is kept with. */
  private rowStartsWithin(table: Table, layout: RowLayout, from: number, room: number, blocks: Block[], index: number, width: number): boolean {
    for (let at = from; at < layout.rows.length; at++) {
      const row = layout.rows[at];
      if (at > from && this.startsPage(table, at)) return true;
      const keeps = this.keepsNext(table, at);
      const free = room - this.closing(table, at);
      if (!keeps && this.maySplit(table, at)) {
        return row.least <= free + 0.01 || this.splitRow({ ...row, height: row.least }, free, layout.margins) !== null;
      }
      const whole = row.height <= free + 0.01;
      if (!whole || !keeps) return whole;
      room -= row.height;
    }
    return !this.keepsNext(table, layout.rows.length - 1) || this.startsWithin(blocks, index + 1, width, room);
  }

  /** Word lets a row break across pages unless told not to. Since Word 2013 a floating table is not asked. */
  private maySplit(table: Table, index: number): boolean {
    const row = table.rows[index];
    return (!row?.header && !row?.cantSplit) || (table.props.float !== undefined && this.doc.settings.compatibility >= 15);
  }

  /**
   * Whether a row stays on the page of the one after it: the first paragraph
   * of its first cell says so. Rows of a floating table never do.
   */
  private keepsNext(table: Table, index: number): boolean {
    return !table.props.float && firstParagraph(table.rows[index])?.props.keepNext === true;
  }

  /* ------------------------------------------------------------ lines */

  /**
   * Finds where words meet equations on a line: the space between them, or
   * the entry behind the seam where there is none. Returns the text size.
   */
  private equationEdges(placed: Placed[], after: number, last: number, edges: Map<number, number>): number {
    let size = 0;
    for (let index = after + 1; index < last; index++) {
      const [entry, next] = [placed[index], placed[index + 1]];
      if (isSpace(entry)) {
        if (index > after + 1 && (placed[index - 1].item.t === 'math' || next.item.t === 'math')) edges.set(index, 0);
      } else if (!isSpace(next) && (entry.item.t === 'math') !== (next.item.t === 'math')) edges.set(index + 1, 0);
      if (entry.item.t === 'text') size = Math.max(size, entry.item.full);
    }
    return size;
  }

  /**
   * Draws one line: alignment, justification, tab leaders, underlines, and
   * highlight. Shared by the page flow and by frames (cells, text boxes).
   */
  drawLine(
    line: Line,
    paragraph: Paragraph,
    left: number,
    width: number,
    top: number,
    ops: Layered[],
    anchors: AnchorRequest[],
    paraTop: number,
    /** The paragraph's first line, which starts where the paragraph does: above its own space. */
    first = false,
  ) {
    const props = paragraph.props;
    const align = props.align ?? 'left';
    // Negative when Word squeezed the spaces to fit the last word.
    const slack = line.limit - line.end;
    let shift = 0;
    let extraPerSpace = 0;
    /** Where words meet an equation: the entry widened, or the one moved along. */
    const edges = new Map<number, number>();

    const lastTab = line.placed.reduce((acc, entry, index) => (entry.item.t === 'tab' ? index : acc), -1);
    const trailing = (() => {
      let index = line.placed.length - 1;
      while (index >= 0) {
        const item = line.placed[index].item;
        if (item.t === 'text' && item.space) index--;
        else if (item.t === 'break' || item.t === 'anchor') index--;
        else break;
      }
      return index;
    })();

    if (line.settled) shift = 0;
    else if (align === 'center') shift = Math.max(0, slack) / 2;
    else if (align === 'right') shift = Math.max(0, slack);
    else if (align === 'both' || align === 'distribute') {
      const stretch = align === 'distribute' || !line.last || (line.endsWithBreak && !line.pageBreak);
      const spaceWidth = line.placed
        .filter((entry, index) => index > lastTab && index < trailing && entry.item.t === 'text' && entry.item.space)
        .reduce((sum, entry) => sum + entry.width, 0);
      // Spaces stretch to fill a full line, or squeeze on any line that only
      // fits because Word compressed them.
      if (spaceWidth > 0 && (stretch || slack < 0)) extraPerSpace = slack / spaceWidth;
      if (extraPerSpace !== 0 && this.doc.styles.eastAsian) {
        const size = this.equationEdges(line.placed, lastTab, trailing, edges);
        const inside = [...edges.keys()].reduce((sum, index) => sum + (isSpace(line.placed[index]) ? oneSpace(line.placed[index]) : 0), 0);
        const less = EQUATION_EDGE * size;
        const each = size / 4;
        if (edges.size > 0 && spaceWidth - inside > 0.01) {
          const all = (slack + edges.size * less) / (spaceWidth - inside + edges.size * each);
          extraPerSpace = slack > 0 && all * each > less ? all : slack / (spaceWidth - inside);
          for (const index of edges.keys()) edges.set(index, Math.max(0, extraPerSpace * each - less));
        } else edges.clear();
      }
    }

    const baseline = top + line.baseline;
    let offset = shift;
    /** What underlines and strikes are drawn along, gathered as the line is set. */
    const spans: (Span | null)[] = [];
    /** And what is highlighted: the space after a list's number too. */
    const grounds: { x: number; w: number; color: string }[] = [];
    const ruled = (item: TextItem | TabItem, x: number, w: number) => {
      const { face, color, props: run } = item;
      const ground = run.highlight || run.shading;
      if (ground) grounds.push({ x, w, color: ground });
      // Between a list's number and its text no line is drawn.
      if (item.label && (item.t === 'tab' || item.space)) return spans.push(null);
      const scripted = run.vertAlign === 'superscript' || run.vertAlign === 'subscript';
      const full = item.t === 'text' ? item.full : item.size;
      const rise = item.t === 'text' ? item.rise : (run.position ?? 0);
      return spans.push({ props: run, color, face, size: scripted ? face.script(full, false).size : full, rise, x, w, blank: item.t === 'tab' || item.space });
    };

    /** What can be clicked, a link's pieces side by side as one. */
    const areas: { x: number; w: number; link: Link }[] = [];
    const click = (link: Link | undefined, x: number, w: number) => {
      const last = areas[areas.length - 1];
      if (!link) return;
      if (last && sameLink(last.link, link) && Math.abs(last.x + last.w - x) < 0.5) last.w = x + w - last.x;
      else areas.push({ x, w, link });
    };
    const mark = (names: string[] | undefined, x: number) => {
      for (const name of names ?? []) ops.push({ layer: 1, order: 0, op: { kind: 'bookmark', x, y: first ? paraTop : top, name } });
    };
    // On every line, for the first drawn is the one that counts.
    mark(paragraph.bookmarks, left);

    for (const [index, entry] of line.placed.entries()) {
      const item = entry.item;
      if (edges.has(index) && !isSpace(entry)) offset += edges.get(index)!;
      const x = left + entry.x + offset;
      if (item.t === 'text' || item.t === 'tab') mark(item.props.bookmarks, x);

      if (item.t === 'text') {
        if (item.space) {
          const edge = edges.get(index);
          const own = edge === undefined ? entry.width : entry.width - oneSpace(entry);
          const extra = (edge ?? 0) + (index > lastTab && index < trailing ? extraPerSpace * own : 0);
          offset += extra;
          // Not at the end of a line.
          if (index < trailing || this.doc.settings.underlineTrailing) ruled(item, x, entry.width + extra);
          if (index < trailing) click(item.props.link, x, entry.width + extra);
          continue;
        }
        ops.push({ layer: 1, order: 0, op: { kind: 'text', x, y: baseline - item.rise, text: item.text, face: item.face, size: item.size, color: item.color, width: kerned(item.props) ? item.width : undefined, spacing: item.props.spacing } });
        ruled(item, x, entry.width);
        click(item.props.link, x, entry.width);
      } else if (item.t === 'tab') {
        ruled(item, x, entry.width);
        click(item.props.link, x, entry.width);
        if (entry.leader) {
          const dot = item.face.width(entry.leader.char, item.size);
          const from = left + entry.leader.from + offset;
          const to = left + entry.leader.to + offset;
          // Leader characters sit on a grid that starts at the page's edge,
          // like Word's, so rows of a table of contents line up.
          const start = Math.ceil(from / dot - 0.01) * dot;
          const count = Math.floor((to - start) / dot + 0.01);
          if (count > 0) {
            ops.push({
              layer: 1,
              order: 0,
              op: { kind: 'text', x: start, y: baseline, text: entry.leader.char.repeat(count), face: item.face, size: item.size, color: item.color },
            });
          }
        }
      } else if (item.t === 'drawing') {
        spans.push(null);
        click(item.link, x, item.width);
        const { around, within } = item;
        const top = baseline - item.height;
        const drawn: Layered[] = within ? [] : ops;
        const from = within ? { x: around.left, y: around.top } : { x: x + around.left, y: top + around.top };
        for (const shape of item.shapes) this.drawShape(shape, from.x, from.y, 1, 0, drawn, this.page?.number);
        if (within) {
          // Turned back by as much as the text will be.
          const back = within === 270 ? turnTo(x + item.width, top, 90) : turnTo(x, top + item.height, 270);
          for (const layered of drawn) ops.push({ ...layered, turn: layered.turn ? withinTurn(back, layered.turn) : back });
        }
      } else if (item.t === 'math') {
        spans.push(null);
        const drawn: DrawOp[] = [];
        item.draw(x, baseline, drawn);
        if (entry.tag !== undefined) item.display?.tag?.draw(x + entry.tag, baseline, drawn);
        for (const op of drawn) ops.push({ layer: 1, order: 0, op });
      } else if (item.t === 'anchor') {
        anchors.push({ anchor: item.anchor, paraTop, lineTop: first ? paraTop : top, columnLeft: left });
      }
    }
    drawGrounds(grounds, baseline - line.ground.above, line.ground.above + line.ground.below, ops);
    drawRules(spans, baseline, ops);
    for (const { x, w, link } of areas) ops.push({ layer: 1, order: 0, op: { kind: 'link', x, y: top, w, h: line.height, link } });
    void width;
  }

  /* ---------------------------------------------------------- frames */

  /**
   * Lays blocks out in a box with no page breaks — a table cell, a text box,
   * a header or footer. Coordinates in the result are relative to the box.
   * In a table cell (`cell`), a floating object that text wraps around is
   * placed right away, inside the cell; the text flows around it and the
   * cell grows to hold it.
   */
  frame(blocks: Block[], width: number, extra: Partial<LayoutContext> = {}, cell = false, given: Given = {}): FrameResult {
    const context = { ...this.context, ...extra };
    const modern = this.doc.settings.compatibility >= 15;
    const guarded = !cell || modern;
    const ops: Layered[] = [];
    const bands: number[] = [];
    const anchors: AnchorRequest[] = [];
    const marks: FrameResult['marks'] = [];
    const starts: number[] = [];
    const spans: FrameResult['spans'] = [];
    const tables: InnerTable[] = [];
    const exclusions: Exclusion[] = [];
    const down = context.reach?.down;
    const tall = this.page ? this.page.bodyBottom - this.page.bodyTop : Infinity;
    let y = 0;
    /** The lowest wrapped object: the cell reaches at least this far. */
    let reach = 0;
    let previousAfter = 0;

    /** Records which line the ops drawn since the last call belong to. */
    const tag = (band: number, line = true) => {
      while (bands.length < ops.length) bands.push(band);
      if (line && starts[starts.length - 1] !== band) starts.push(band);
    };
    const held = new Map<Anchor, { x: number; y: number }>();
    const place = (request: AnchorRequest) => {
      const at = this.anchorPosition(request, this.doc.sections[0], { width });
      held.set(request.anchor, at);
      exclusions.push(exclusionFor(request.anchor, at.x, at.y));
      spans.push({ top: at.y, bottom: at.y + request.anchor.height, owner: request.paraTop });
      reach = Math.max(reach, at.y + request.anchor.height + request.anchor.distance.bottom);
    };

    /** Puts what a table looks like in the frame, all of it on the line at `line`. */
    const put = (result: FrameResult, top: number, line: number, floats: boolean) => {
      for (const layered of result.ops) ops.push(moved(layered, 0, top));
      tag(line, !floats);
      for (const request of result.anchors) anchors.push({ ...shiftRequest(request, 0, top), ...(floats && { paraTop: line }) });
    };
    /** A floating table: what comes after it, from block `next` on, goes beside it. */
    const float = (table: Table, area: Exclusion, result: FrameResult, top: number, next: number) => {
      put(result, top, y, true);
      const bottom = top + result.height;
      if (!exclusions.includes(area)) exclusions.push(area);
      spans.push({ top, bottom, owner: y });
      for (const inner of result.tables) {
        tables.push({
          top,
          bottom,
          owner: y,
          divide: (limit, anywhere) => {
            const parts = inner.divide(limit, anywhere);
            const rest = parts ? { table, area, result: parts.tail } : undefined;
            if (!parts && result.height > limit + 0.01) return null;
            return { head: parts?.head ?? result, tail: this.frame(blocks.slice(next), width, extra, cell, { rest }) };
          },
        });
      }
      // Of two anchored in the same text, the first belongs to what is above the second.
      y += 0.02;
      // A header or footer does not grow with it: it stands on the page.
      if (!down) reach = Math.max(reach, bottom + (modern ? (table.props.float?.distance.bottom ?? 0) : 0));
    };
    if (given.rest) {
      const { table, area, result } = given.rest;
      float(table, { ...area, y0: 0, y1: result.height + (table.props.float?.distance.bottom ?? 0) }, result, 0, 0);
    }
    for (const { area } of given.foreseen?.values() ?? []) exclusions.push(area);

    for (const [blockIndex, block] of blocks.entries()) {
      if (block.kind === 'table' && block.props.float && (cell || down)) {
        const layout = this.layoutRows(block, 0, width, context);
        const { frame: result } = this.innerRows(block, layout, { index: 0 }, Infinity, true);
        const planned = given.foreseen?.get(block);
        // The page and its margins stand for the cell here, and there is no lining up with its height.
        const { props } = block;
        const own = () => Math.max(0, (this.placedByText(props.float!) ? y : 0) + (props.float!.yAlign ? 0 : props.float!.y));
        let top = planned?.top ?? (down ? Math.min(this.floatTop(props.float!, heightOf(layout), y, down), down.page.to - result.height) : own());
        // One that a page may not hold divides, which takes all text before it out of its way.
        if (!planned && !down && top + result.height > tall - TALL_ROW_MARGIN) top = Math.max(y, Math.min(top, tall - TALL_ROW_MARGIN - result.height));
        const area = planned?.area ?? this.floatArea(block, layout.edges, top, top + result.height);
        // Text is already set where it stands: the cell is set again around it.
        if (!planned && y > 0.01 && area.y0 < y - 0.01 && area.x0 < width && area.x1 > 0) {
          const foreseen = new Map(given.foreseen).set(block, { top, area });
          return this.frame(blocks, width, extra, cell, { ...given, foreseen });
        }
        float(block, area, result, top, blockIndex + 1);
        continue;
      }
      if (block.kind === 'table') {
        const placed = this.besideFloats(block, this.layoutRows(block, 0, width, context), exclusions, y, Infinity, 0, width, context);
        const { frame: result } = this.innerRows(block, placed.layout, { index: 0 }, Infinity, true);
        y = placed.y;
        put(result, y, y, false);
        for (const table of result.tables) tables.push(loweredTable(table, y));
        y += result.height;
        // Since Word 2013 its last row may be kept with the text below it.
        const followed = cell && guarded && blockIndex < blocks.length - 1 && this.keepsNext(block, block.rows.length - 1);
        marks.push({ at: y, fit: y, inside: followed });
        previousAfter = 0;
        continue;
      }

      const props = block.props;
      // Automatic space is left out at the top and the bottom.
      let before = props.beforeAuto ? (blockIndex > 0 ? 14 : 0) : (props.before ?? 0);
      before = Math.max(0, before - previousAfter);
      const after = props.afterAuto ? (blockIndex < blocks.length - 1 ? 14 : 0) : (props.after ?? 0);

      const paraTop = y;
      const box = new ParagraphBox(block, blocks[blockIndex - 1], blocks[blockIndex + 1], after);
      y = box.open(y, before, false);
      const top = y;
      const head = y - paraTop;
      const items = itemsOf(block, context);
      // Since Word 2013 a paragraph whose lines are kept together is so in a cell too.
      const joined = cell && guarded && !context.loose && props.keepLines === true;
      // So is one kept with the next, which then follows on the same page.
      const followed = cell && guarded && props.keepNext === true && block !== blocks[blocks.length - 1];
      const wrapped = (cell || exclusions.some((e) => e.table)) && (exclusions.some((e) => e.y1 > y) || items.some((item) => item.t === 'anchor' && wraps(item.anchor)));

      if (!wrapped) {
        const lines = breakLines(block, items, width, context);
        // Widow/orphan control holds inside a cell too: a row does not break
        // after a paragraph's first line or before its last. Measured: Word
        // moved a row whole rather than leave one line of a cell behind.
        // Before Word 2013 it did not.
        const widow = guarded && props.widowControl !== false && lines.length > 1;
        for (const [lineIndex, line] of lines.entries()) {
          this.drawLine(line, block, 0, width, y, ops, anchors, paraTop, lineIndex === 0);
          tag(y);
          y += line.height;
          const count = lineIndex + 1;
          const apart = widow && count < lines.length && (count < 2 || lines.length - count < 2);
          marks.push({ at: y, fit: count === lines.length && box.foot > 0 ? y + box.foot : y - line.hang, inside: count < lines.length ? joined || apart : followed });
        }
      } else {
        // As on the page: each line where it fits beside the objects.
        const breaker = new LineBreaker(block, items, width, context);
        let started = false;
        const request = (anchor: Anchor, lineTop: number): AnchorRequest => ({ anchor, paraTop, lineTop, columnLeft: 0 });
        for (const item of items) if (item.t === 'anchor' && wraps(item.anchor) && !hangsFromLine(item.anchor)) place(request(item.anchor, paraTop));
        const bottoms: FrameResult['marks'] = [];
        while (!breaker.done()) {
          const full = breaker.attempt()!;
          for (const { item } of full.line.placed) if (item.t === 'anchor' && wraps(item.anchor) && !held.has(item.anchor)) place(request(item.anchor, started ? y : y - head));
          const { free, placed } = setLine(breaker, full, exclusions, y, 0, width);
          if (placed.length === 0) {
            y = nextTry(y, full.line, free!);
            if (!started) y = box.open(free!.tight ? y - head : y, before, false);
            continue;
          }
          started = true;
          box.lane(y, ...clearOf(free, 0, width));
          for (const line of placed) {
            const count = anchors.length;
            this.drawLine(line, block, 0, width, y, ops, anchors, paraTop);
            for (const drawn of anchors.slice(count)) {
              if (!wraps(drawn.anchor)) continue;
              if (!held.has(drawn.anchor)) place(drawn);
              drawn.fixed = held.get(drawn.anchor);
            }
          }
          tag(y);
          const tallest = placed.reduce((a, b) => (b.height > a.height ? b : a));
          y += tallest.height;
          bottoms.push({ at: y, fit: y - tallest.hang });
        }
        const widow = guarded && props.widowControl !== false && bottoms.length > 1;
        bottoms.forEach((bottom, index) => {
          const count = index + 1;
          const apart = widow && count < bottoms.length && (count < 2 || bottoms.length - count < 2);
          marks.push({ ...bottom, inside: count < bottoms.length ? joined || apart : followed });
        });
      }

      box.close(y, true, 0, width, ops);
      tag(top, false);
      y += box.foot + after;
      previousAfter = after;
    }

    return { height: Math.max(y, reach), ops, anchors, marks, spans, bands, starts, tables, areas: down && exclusions.filter((e) => e.table) };
  }

  /* ---------------------------------------------------------- tables */

  /** Half of the table's outer left and right borders, which lie outside its columns: its first row's count. */
  private outerHalves(table: Table): [number, number] {
    const cells = table.rows[0]?.cells ?? [];
    const half = (cell: Cell | undefined, side: 'left' | 'right') => (cell ? thicknessOf(this.edge(table, cell, side, true)) / 2 : 0);
    return [half(cells[0], 'left'), half(cells[cells.length - 1], 'right')];
  }

  /** The least width blocks need — their longest word, picture or table — and what they take without wrapping. */
  private contentWidths(blocks: Block[], turn?: Cell['turn']): { min: number; max: number } {
    if (turn) {
      // Measured: turned text asks for one line of each paragraph, however many it will take.
      const { height } = this.frame(blocks, UNBROKEN, { vertical: true, turn, within: 'fitted' }, true);
      return { min: height, max: height };
    }
    let [min, max] = [0, 0];
    for (const block of blocks) {
      const own = block.kind === 'table' ? this.nestedWidths(block) : paragraphWidths(block, itemsOf(block, { ...this.context, within: 'fitted' }), this.doc.settings.compatibility >= 15, this.doc.settings.defaultTabStop || 36);
      min = Math.max(min, own.min);
      max = Math.max(max, own.max);
    }
    return { min, max };
  }

  /** What a table inside a cell needs of it. A width in points is kept to, a share of the cell is not. */
  private nestedWidths(table: Table): { min: number; max: number } {
    const { width, indent = 0, align } = table.props;
    const [before, after] = this.outerHalves(table);
    const around = before + after + (align === 'center' || align === 'right' ? 0 : Math.max(0, indent));
    const columns = columnNeeds(table.grid.length, this.cellWidths(table));
    const least = columns.reduce((sum, { min }) => sum + min, 0);
    const asked = width?.type === 'points' && width.value > 0 ? Math.max(width.value, least) : undefined;
    return { min: (asked ?? least) + around, max: (asked ?? naturalWidth(columns)) + around };
  }

  /**
   * What a cell keeps clear left and right of its text: its margins, or where
   * they are narrower, the halves of its borders that lie inside it. A cell
   * with space around it has its borders beside its margins instead.
   */
  private sides(table: Table, cell: Cell, column: number, columns: number): { left: number; right: number } {
    const { left = 0, right = 0 } = { ...table.props.cellMargins, ...cell.margins };
    if (table.props.cellSpacing) return { left, right };
    const before = thicknessOf(this.edge(table, cell, 'left', column === 0)) / 2;
    const after = thicknessOf(this.edge(table, cell, 'right', column + Math.max(1, cell.span) >= columns)) / 2;
    const own = Math.max(left, before);
    return { left: own, right: Math.max(right, before + after - own) };
  }

  private cellWidths(table: Table): CellWidth[] {
    const known = this.cellWidthsOf.get(table);
    if (known) return known;
    const columns = table.grid.length;
    const out: CellWidth[] = [];
    for (const row of table.rows) {
      let column = row.gridBefore;
      const empty = { min: 0, max: 0, bare: 0 };
      if (column > 0 && row.before?.value) out.push({ from: 0, to: column, ...empty, asked: row.before });
      for (const cell of row.cells) {
        const span = Math.max(1, cell.span);
        const [from, to] = [Math.min(column, columns), Math.min(column + span, columns)];
        const sides = this.sides(table, cell, column, columns);
        let around = sides.left + sides.right;
        let gap = 0;
        if (table.props.cellSpacing) {
          const own = this.spacedCell(table, { cell, column, span, x0: 0, x1: 0 }, columns);
          gap = own.x0 - own.x1;
          around += gap + thicknessOf(own.left) + thicknessOf(own.right);
        }
        // What a vertically merged cell holds below its first row is not shown.
        const { min, max } = this.contentWidths(cell.vMerge === 'continue' ? [] : cell.blocks, cell.turn);
        const box: CellWidth = { from, to, min: min + around, max: max + around, bare: around, gap, asked: cell.width };
        // Text that is not to wrap still does in a cell of a given width, which then does not shrink.
        if (cell.noWrap) box.min = Math.max(box.min, cell.width?.value ? (cell.width.type === 'points' ? cell.width.value : 0) : box.max);
        out.push(box);
        column += span;
      }
      // A row that just ends early leaves its last columns as wide as the grid has them.
      const rest: TableWidth = { type: 'points', value: table.grid.slice(column).reduce((sum, value) => sum + value, 0) };
      const after = row.gridAfter ? row.after : rest;
      if (column < columns && after?.value) out.push({ from: column, to: columns, ...empty, asked: after });
    }
    this.cellWidthsOf.set(table, out);
    return out;
  }

  private readonly cellWidthsOf = new WeakMap<Table, CellWidth[]>();

  /** Whether a table's columns keep their widths whatever is in them. Inside another table, that one decides. */
  private isFixed(table: Table, within: LayoutContext['within']): boolean {
    return within ? within === 'fixed' : Boolean(table.props.fixed);
  }

  private columnGrid(table: Table, width: number, within: LayoutContext['within']): number[] {
    const { indent = 0, align, cellMargins, cellSpacing = 0 } = table.props;
    const [before, after] = this.outerHalves(table);
    let room = width;
    if (align !== 'center' && align !== 'right') room -= within ? Math.max(0, indent) : indent;
    // Before Word 2013 the text, not the cells' edges, lined up with the margins.
    if (this.doc.settings.compatibility < 15 && !within) {
      room += (cellMargins?.left ?? 0) + (cellMargins?.right ?? 0);
      if (cellSpacing > 0) room += 4 * cellSpacing + 2 * (before + after);
    } else room -= before + after;
    room = Math.max(1, room);
    if (this.isFixed(table, within)) return fixedGrid(table.grid, this.cellWidths(table), table.props.width, room);
    return fittedGrid(table.grid, this.cellWidths(table), table.props.width, room);
  }

  private tableGeometry(table: Table, left: number, width: number, { within, reach }: LayoutContext) {
    const grid = this.columnGrid(table, width, within);
    const total = grid.reduce((sum, value) => sum + value, 0);
    const { indent, align, borders, cellSpacing = 0, cellMargins = {} } = table.props;
    const corner = table.rows[0]?.cells[0];
    // The cells of a spaced table stand clear of its own border, half of which
    // is outside. A thicker one around its first cell counts instead.
    const rim = cellSpacing > 0 ? Math.max(thicknessOf(borders?.left), thicknessOf(corner && this.edge(table, corner, 'left', true))) / 2 : 0;
    // Inside another table, a table is placed as in Word 2013 whatever the document's age,
    // and never further left than its cell's text.
    const modern = within !== undefined || this.doc.settings.compatibility >= 15;
    let x0 = left + (within ? Math.max(0, indent ?? 0) : (indent ?? 0)) + rim;
    if (align === 'center') x0 = left + (width - total) / 2 + rim;
    else if (align === 'right') x0 = left + width - total + rim;
    if (modern && cellSpacing === 0) {
      // The borders' outer edges are what is aligned, and half of a border
      // lies outside its cell. Measured: the first row's borders count.
      const [before, after] = this.outerHalves(table);
      x0 += align === 'center' ? (before - after) / 2 : align === 'right' ? -after : before;
    }
    if (!modern) {
      // Before Word 2013 the text of the first cell, not the table's edge, stood at the margin.
      const margin = corner?.margins?.left ?? cellMargins.left ?? 0;
      if (align === 'right') x0 += margin;
      else if (align !== 'center' && indent !== undefined) {
        x0 -= margin;
        if (corner && cellSpacing > 0) x0 -= rim + 2 * cellSpacing + thicknessOf(this.edge(table, corner, 'left', true));
      }
    }
    const float = table.props.float;
    if (float) {
      // A floating table lines up like any other, with the text, the margins
      // or the page. The table's own alignment outdoes its place.
      const { from, to } = (float.horzAnchor === 'page' ? reach?.page : float.horzAnchor === 'margin' ? reach?.margin : undefined) ?? { from: left, to: left + width };
      const [before, after] = !modern ? [0, 0] : cellSpacing > 0 ? [rim, rim] : this.outerHalves(table);
      const spec = align === 'center' || align === 'right' ? align : float.xAlign;
      const margin = modern ? 0 : (corner?.margins?.left ?? cellMargins.left ?? 0);
      if (spec === 'center') x0 = (from + to - total + before - after) / 2;
      else if (spec === 'right') x0 = to - total - after + margin;
      else {
        x0 = from + (spec ? 0 : float.x) + before - margin;
        if (!modern && corner && cellSpacing > 0) x0 -= 2 * cellSpacing + thicknessOf(this.edge(table, corner, 'left', true));
      }
      if (reach?.closed) x0 = Math.max(reach.page.from + before, Math.min(x0, reach.page.to - total - after));
    }
    const edges = [x0];
    for (const column of grid) edges.push(edges[edges.length - 1] + column);
    return edges;
  }

  /**
   * With cell spacing, the box a cell draws within its columns, and the borders
   * of that box, which take room from its text. Cells keep the spacing clear on
   * every side, and twice of it from the table's edge. Measured in Word.
   */
  private spacedCell(table: Table, box: { cell: Cell; column: number; span: number; x0: number; x1: number }, columns: number) {
    const spacing = table.props.cellSpacing ?? 0;
    const first = box.column === 0;
    const last = box.column + box.span >= columns;
    return {
      x0: box.x0 + (first ? 2 : 1) * spacing,
      x1: box.x1 - (last ? 2 : 1) * spacing,
      left: this.edge(table, box.cell, 'left', first),
      right: this.edge(table, box.cell, 'right', last),
    };
  }

  /**
   * The border one edge of a cell takes room for. At the table's edge that is
   * the table's own border, but where cells stand apart they show `ownEdge`.
   */
  private edge(table: Table, cell: Cell, side: 'top' | 'bottom' | 'left' | 'right', outer: boolean): BorderLine | null {
    const own = cell.borders?.[side];
    if (own !== undefined) return own;
    const borders = table.props.borders ?? {};
    const fallback =
      side === 'top' || side === 'bottom'
        ? outer
          ? borders[side]
          : borders.insideH
        : outer
          ? borders[side]
          : borders.insideV;
    return fallback ?? null;
  }

  /** The border a cell of a table with cell spacing shows: on every side the one between cells. */
  private ownEdge(table: Table, cell: Cell, side: 'top' | 'bottom' | 'left' | 'right'): BorderLine | null {
    return this.edge(table, cell, side, false);
  }

  /**
   * With cell spacing, the room a table's bottom border takes at the end of a
   * page, below row `index`. The last row has it in its height.
   */
  private closing(table: Table, index: number): number {
    return table.props.cellSpacing && index < table.rows.length - 1 ? thicknessOf(table.props.borders?.bottom) : 0;
  }

  /**
   * The borders a table shows. Where two cells meet, the stronger of their
   * borders does; inside a vertically merged cell there is none, and each
   * row's part of it brings its own. At the end of a page the table closes
   * with its outer border, as it opens with it on the next.
   */
  private tableRules(table: Table, columns: number): { rows: Pick<RowBox, 'top' | 'inner' | 'upright'>[]; between: RowLayout['between'] } {
    type Place = { cell: Cell; from: number; to: number; merged: boolean };
    const merges = new Set<number>();
    const grid = table.rows.map((row) => {
      const places: (Place | undefined)[] = [];
      let column = row.gridBefore;
      for (const cell of row.cells) {
        const from = column;
        column += Math.max(1, cell.span);
        const merged = cell.vMerge === 'continue' && merges.has(from);
        if (cell.vMerge === 'restart') merges.add(from);
        else if (!merged) merges.delete(from);
        const place = { cell, from, to: Math.min(column, columns), merged };
        for (let at = from; at < place.to; at++) places[at] = place;
      }
      return places;
    });
    const across = (borderAt: (at: number) => BorderLine | null): RowRule[] => {
      const out: RowRule[] = [];
      for (let at = 0; at < columns; at++) {
        const border = borderAt(at);
        if (!border) continue;
        const last = out[out.length - 1];
        const same = last?.to === at && last.border.style === border.style && last.border.width === border.width && last.border.color === border.color;
        if (same) last.to = at + 1;
        else out.push({ from: at, to: at + 1, border });
      }
      return out;
    };
    const between = (upper: number, lower?: number) =>
      across((at) => {
        const [above, below] = [grid[upper][at], lower === undefined ? undefined : grid[lower]?.[at]];
        if (below?.merged) return null;
        return stronger(
          above ? this.edge(table, above.cell, 'bottom', lower === undefined) : null,
          below ? this.edge(table, below.cell, 'top', false) : null,
        );
      });
    const rows = grid.map((places) => {
      const upright: RowBox['upright'] = [];
      for (let at = 0; at <= columns; at++) {
        const [before, after] = [at > 0 ? places[at - 1] : undefined, places[at]];
        if (before === after) continue;
        const border = stronger(
          before ? this.edge(table, before.cell, 'right', at >= columns) : null,
          after ? this.edge(table, after.cell, 'left', at === 0) : null,
        );
        if (border) upright.push({ at, border });
      }
      return {
        upright,
        top: across((at) => (places[at] ? this.edge(table, places[at].cell, 'top', true) : null)),
        inner: Math.max(0, ...Array.from(places, (place) => thicknessOf(place ? this.edge(table, place.cell, 'top', false) : null))),
      };
    });
    return { rows, between };
  }

  private layoutRows(table: Table, left: number, width: number, context: LayoutContext): RowLayout {
    const edges = this.tableGeometry(table, left, width, context);
    const within = this.isFixed(table, context.within) ? 'fixed' : 'fitted';
    const margins = table.props.cellMargins ?? {};
    const spacing = table.props.cellSpacing ?? 0;

    /**
     * Horizontal borders take up room: Word puts each row's bottom border
     * (and the table's top border) between the rows rather than over them.
     * Measured: a 30pt row with 0.5pt borders is 30.5pt from border to border.
     */
    const rows: RowBox[] = [];
    const openMerges = new Map<number, CellBox>();
    const { rows: rules, between } = this.tableRules(table, edges.length - 1);

    table.rows.forEach((row, rowIndex) => {
      let column = row.gridBefore;
      const boxes: CellBox[] = [];
      for (const cell of row.cells) {
        const span = Math.max(1, cell.span);
        const x0 = edges[Math.min(column, edges.length - 1)];
        const x1 = edges[Math.min(column + span, edges.length - 1)];
        if (cell.vMerge === 'continue' && openMerges.has(column)) {
          openMerges.get(column)!.rowSpan++;
          column += span;
          continue;
        }
        const sides = this.sides(table, cell, column, edges.length - 1);
        let room = x1 - x0;
        if (spacing > 0) {
          const own = this.spacedCell(table, { cell, column, span, x0, x1 }, edges.length - 1);
          room = own.x1 - own.x0 - thicknessOf(own.left) - thicknessOf(own.right);
        }
        const inner = Math.max(1, room - sides.left - sides.right);
        const own: LayoutContext = { ...context, backdrop: cell.shading ?? context.backdrop, within, loose: context.loose || table.props.float !== undefined };
        const set = (length: number, before: number, after: number) =>
          this.frame(cell.blocks, length, { ...own, vertical: cell.turn !== undefined, turn: cell.turn, reach: { page: { from: -before, to: length + after }, margin: { from: 0, to: length }, closed: true } }, true);
        const box: CellBox = {
          cell,
          column,
          span,
          x0,
          x1,
          frame: cell.turn ? emptyFrame() : set(inner, sides.left, sides.right),
          turned: cell.turn && ((length) => set(length, 0, 0)),
          rowSpan: 1,
        };
        boxes.push(box);
        if (cell.vMerge === 'restart') openMerges.set(column, box);
        else openMerges.delete(column);
        column += span;
      }

      const contentHeight = Math.max(
        0,
        ...boxes
          .filter((box) => box.cell.vMerge !== 'restart')
          .map((box) => box.frame.height + (box.cell.margins?.top ?? margins.top ?? 0) + (box.cell.margins?.bottom ?? margins.bottom ?? 0)),
      );
      let height = contentHeight;
      if (row.cells.some((cell) => cell.turn)) height = Math.max(height, this.turnedRowHeight(row, boxes, margins, context));
      if (row.height !== undefined) {
        // A minimum row height leaves the cells' top and bottom margins out.
        // Measured: 18.75pt with 0.75pt margins gave a 20.42pt row.
        const pad = Math.max(0, ...boxes.map((box) => (box.cell.margins?.top ?? margins.top ?? 0) + (box.cell.margins?.bottom ?? margins.bottom ?? 0)));
        height = row.heightRule === 'exact' ? row.height : Math.max(height, row.height + pad);
      }
      const isLastRow = rowIndex === table.rows.length - 1;
      const { top, inner, upright } = rules[rowIndex];
      let below = Math.max(0, ...between(rowIndex, isLastRow ? undefined : rowIndex + 1).map((rule) => thickness(rule.border)));
      let above = rowIndex === 0 ? Math.max(0, ...top.map((rule) => thickness(rule.border))) : 0;
      if (spacing > 0) {
        // With cell spacing every cell is its own bordered box, set apart
        // from its neighbours. Measured: 0.75pt spacing and 0.25pt borders
        // made each row 1.75pt taller than without spacing.
        above = spacing + Math.max(0, ...boxes.map((box) => thicknessOf(this.edge(table, box.cell, 'top', rowIndex === 0))));
        below = spacing + Math.max(0, ...boxes.map((box) => thicknessOf(this.edge(table, box.cell, 'bottom', isLastRow))));
        // The table's own border sits the spacing away from the outer cells.
        const outer = table.props.borders ?? {};
        if (rowIndex === 0) above += spacing + thicknessOf(outer.top);
        if (isLastRow) below += spacing + thicknessOf(outer.bottom);
        // Measured: an exact height takes in the room above the text, not the one below.
        if (row.heightRule === 'exact') height = Math.max(0, height - above);
      }
      const floor = row.height !== undefined && row.heightRule !== 'exact' ? row.height + above + below + Math.max(0, ...boxes.map((box) => padding(box, margins))) : 0;
      rows.push({ boxes, floor, height: height + above + below, least: height + above + below, header: row.header, above, below, top, inner, upright });
    });

    this.makeRoom(table, rows, margins);
    return { rows, edges, margins, between };
  }

  /**
   * What a row with turned text is high by itself. Such text is as long as the
   * row is high and does not ask for more. Where there is no other, the last
   * paragraph of the first cell has room for one line. Measured in Word.
   */
  private turnedRowHeight(row: Row, boxes: CellBox[], margins: CellMargins, context: LayoutContext): number {
    const around = Math.max(0, ...boxes.map((box) => padding(box, margins)));
    if (row.cells.some((cell) => !cell.turn && !cell.vMerge)) return around;
    const { blocks, turn } = row.cells[0];
    const last = blocks[blocks.length - 1];
    if (last?.kind !== 'paragraph') return around;
    const alone: Paragraph = { ...last, props: { ...last.props, before: 0, beforeAuto: false } };
    return around + this.frame([alone], UNBROKEN, { ...context, vertical: turn !== undefined, turn }, true).height;
  }

  /** A vertically merged cell may need more room than the rows it spans: the last of them makes it. */
  private makeRoom(table: Table, rows: RowBox[], margins: CellMargins) {
    rows.forEach((row, rowIndex) => {
      for (const box of row.boxes) {
        if (box.cell.vMerge !== 'restart') continue;
        const spanned = rows.slice(rowIndex, rowIndex + box.rowSpan);
        const last = spanned[spanned.length - 1];
        const available = spanned.reduce((sum, r) => sum + r.height, 0);
        const needed = row.above + padding(box, margins) + box.frame.height + last.below;
        if (needed <= available || (box.rowSpan === 1 && table.rows[rowIndex].heightRule === 'exact')) continue;
        last.height += needed - available;
        // Merged with nothing, it is a cell like any other.
        if (box.rowSpan === 1) last.least = Math.max(last.least, needed);
      }
    });
  }

  /**
   * Whether a row starts a page of its own: the first paragraph of its first
   * cell says so. Said anywhere else in a table, Word passes over it. Since
   * Word 2013 it also does in a row kept with the one above it, and in all
   * header rows but the first.
   */
  private startsPage(table: Table, index: number): boolean {
    if (!firstParagraph(table.rows[index])?.props.pageBreakBefore) return false;
    if (index === 0 || this.doc.settings.compatibility < 15) return true;
    const above = table.rows[index - 1];
    return !table.rows[index].header && (above.header || !this.keepsNext(table, index - 1));
  }

  /** Draws what is in a cell, and its shading, over `height` from `y` down. */
  private drawCell(
    table: Table,
    edges: number[],
    margins: CellMargins,
    box: CellBox,
    { y, above, height, below }: { y: number; above: number; height: number; below: number },
    ops: Layered[],
    anchors: AnchorRequest[],
    ground: Ground,
  ) {
    const { shading } = box.cell;
    if (shading) {
      const { last } = ground;
      // One rectangle for neighbours of one colour: side by side, a hairline would show between them.
      if (last && last.fill === shading && last.y === y && last.h === height && Math.abs(last.x + last.w - box.x0) < 0.01) last.w = box.x1 - last.x;
      else {
        ground.last = { kind: 'rect', x: box.x0, y, w: box.x1 - box.x0, h: height, fill: shading };
        ops.push({ layer: 1, order: -2, op: ground.last });
      }
    }
    const top = y + above + (box.cell.margins?.top ?? margins.top ?? 0);
    const { left, right } = this.sides(table, box.cell, box.column, edges.length - 1);
    const text = { l: box.x0 + left, t: top, r: box.x1 - right, b: top + height - above - below - padding(box, margins) };
    this.drawContent(box, text, { from: box.x0, to: box.x1 }, ops, anchors);
  }

  /** Draws the text of a cell that is `cell` wide, `text` being the room its margins leave. */
  private drawContent(box: CellBox, text: Edges, cell: { from: number; to: number }, ops: Layered[], anchors: AnchorRequest[]) {
    const { vAlign, turn } = box.cell;
    const share = vAlign === 'center' ? 0.5 : vAlign === 'bottom' ? 1 : 0;
    if (!box.turned) {
      const top = text.t + share * Math.max(0, text.b - text.t - box.frame.height);
      for (const layered of box.frame.ops) ops.push(moved(layered, text.l, top));
      for (const request of box.frame.anchors) anchors.push(shiftRequest(request, text.l, top));
      return;
    }
    // Turned text is aligned across the cell, and cut off at its sides.
    const frame = box.turned(Math.max(1, text.b - text.t));
    const up = turn === 270;
    const modern = this.doc.settings.compatibility >= 15;
    // Before Word 2013 it did not keep the margin on the side its lines go to, nor start at the other when too much.
    const free = (modern ? text.r - text.l : up ? cell.to - text.l : text.r - cell.from) - frame.height;
    const offset = share * (modern ? Math.max(0, free) : free);
    const start = up ? text.l + offset : text.r - offset;
    const plane = turnTo(start, up ? text.b : text.t, up ? 270 : 90);
    const clip = up ? { top: cell.from - start, bottom: cell.to - start } : { top: start - cell.to, bottom: start - cell.from };
    for (const layered of frame.ops) {
      if (!layered.turn) ops.push({ ...layered, clip, turn: plane });
      else {
        const own = withinTurn(plane, layered.turn);
        // A picture, upright again, ends with the row.
        const upright = own[0] === 1 && own[3] === 1;
        ops.push({ ...layered, turn: own, clip: layered.clip ?? (upright ? { top: text.t - own[5], bottom: text.b - own[5] } : undefined) });
      }
    }
    for (const request of frame.anchors) anchors.push(shiftRequest(request, text.l, text.t));
  }

  /**
   * Draws row `rowIndex` of `layout`. A row split across pages is drawn from
   * a one-row layout holding just that part; `source` is then the row's
   * index in the table, which decides its borders. The border below it is
   * for drawFoot, once it is known what follows on the page. Vertically
   * merged cells are left to `hold`, where there is one.
   */
  private drawRow(
    table: Table,
    layout: RowLayout,
    rowIndex: number,
    top: number,
    ops: Layered[],
    anchors: AnchorRequest[],
    isFirstOnPage: boolean,
    source?: number,
    hold?: (box: CellBox) => void,
  ) {
    const { rows, edges, margins } = layout;
    const row = rows[rowIndex];
    const first = (source ?? rowIndex) === 0;
    if (table.props.cellSpacing) {
      this.drawSpacedRow(table, layout, rowIndex, top, ops, anchors, first || isFirstOnPage, source ?? rowIndex, hold);
      return;
    }
    const ground: Ground = {};
    for (const box of row.boxes) {
      if (hold && box.rowSpan > 1) {
        hold(box);
        continue;
      }
      const spanned = rows.slice(rowIndex, rowIndex + box.rowSpan);
      const height = spanned.reduce((sum, r) => sum + r.height, 0);
      this.drawCell(table, edges, margins, box, { y: top, above: row.above, height, below: spanned[spanned.length - 1].below }, ops, anchors, ground);
    }

    const bottom = top + row.height;
    // The row above already drew the shared edge, as its bottom border.
    if (first || isFirstOnPage) {
      for (const { from, to, border } of row.top) drawBorder(border, false, row.above ? top : top - thickness(border), edges[from], edges[to], true, ops);
    }
    for (const { at, border } of row.upright) drawBorder(border, true, edges[at] - thickness(border) / 2, top, bottom, at < edges.length - 1, ops);
  }

  private drawSpacedCell(
    table: Table,
    edges: number[],
    margins: CellMargins,
    box: CellBox,
    { y, above, height, below }: { y: number; above: number; height: number; below: number },
    ops: Layered[],
    anchors: AnchorRequest[],
  ) {
    const cellMargins = { ...margins, ...box.cell.margins };
    const room = this.spacedCell(table, box, edges.length - 1);
    const sides = {
      top: box.open ? null : this.ownEdge(table, box.cell, 'top'),
      bottom: this.ownEdge(table, box.cell, 'bottom'),
      left: this.ownEdge(table, box.cell, 'left'),
      right: this.ownEdge(table, box.cell, 'right'),
    };
    // They sit right around the text's room, whatever room was left for them.
    const inside = room.x0 + thicknessOf(room.left);
    const x0 = inside - thicknessOf(sides.left);
    const x1 = room.x1 - thicknessOf(room.right) + thicknessOf(sides.right);
    const y0 = y + above - thicknessOf(sides.top);
    const y1 = y + height - below + thicknessOf(sides.bottom);
    if (box.cell.shading) {
      ops.push({ layer: 1, order: -2, op: { kind: 'rect', x: x0, y: y0, w: x1 - x0, h: y1 - y0, fill: box.cell.shading } });
    }

    const { top: mt = 0, bottom: mb = 0, left: ml = 0, right: mr = 0 } = cellMargins;
    const outside = room.x1 - thicknessOf(room.right);
    this.drawContent(box, { l: inside + ml, t: y + above + mt, r: outside - mr, b: y + height - below - mb }, { from: inside, to: outside }, ops, anchors);

    // Measured: past a side without a border, the borders beside it run on to the next cell's room.
    const from = { x: sides.left ? x0 : box.x0, y: sides.top ? y0 : y };
    const to = { x: sides.right ? x1 : box.x1, y: sides.bottom ? y1 : y + height };
    const { top, bottom, left, right } = sides;
    drawSide(top, 'top', true, y0, [from.x, to.x], [!!left, !!right], ops);
    drawSide(bottom, 'bottom', true, y1 - thicknessOf(bottom), [from.x, to.x], [!!left, !!right], ops);
    drawSide(left, 'left', true, x0, [from.y, to.y], [!!top, !!bottom], ops);
    drawSide(right, 'right', true, x1 - thicknessOf(right), [from.y, to.y], [!!top, !!bottom], ops);
  }

  /**
   * A row of a table with cell spacing: every cell is a separate box with
   * all four borders, set `cellSpacing` in from the row, and the table's own
   * border runs around the outside. The one below is for drawFoot.
   */
  private drawSpacedRow(
    table: Table,
    layout: RowLayout,
    rowIndex: number,
    top: number,
    ops: Layered[],
    anchors: AnchorRequest[],
    opensPage: boolean,
    index: number,
    hold?: (box: CellBox) => void,
  ) {
    const { rows, edges, margins } = layout;
    const row = rows[rowIndex];
    for (const box of row.boxes) {
      if (hold && box.rowSpan > 1) {
        hold(box);
        continue;
      }
      const spanned = rows.slice(rowIndex, rowIndex + box.rowSpan);
      const height = spanned.reduce((sum, r) => sum + r.height, 0);
      this.drawSpacedCell(table, edges, margins, box, { y: top, above: row.above, height, below: spanned[spanned.length - 1].below }, ops, anchors);
    }

    const borders = table.props.borders ?? {};
    const [left, right] = this.outerSides(table, edges);
    const down: [number, number] = [top, top + row.height];
    const corners: [boolean, boolean] = [opensPage && !!borders.top, index === table.rows.length - 1 && !!borders.bottom];
    drawSide(borders.left, 'left', false, left, down, corners, ops);
    drawSide(borders.right, 'right', false, right, down, corners, ops);
    if (opensPage) drawSide(borders.top, 'top', false, top, [left, right + thicknessOf(borders.right)], [!!borders.left, !!borders.right], ops);
  }

  /** Where the left and right border of a table with cell spacing start. */
  private outerSides(table: Table, edges: number[]): [number, number] {
    const { left, right } = table.props.borders ?? {};
    return [edges[0] - thicknessOf(left) / 2, edges[edges.length - 1] - thicknessOf(right) / 2];
  }

  /** Closes a table with cell spacing below row `index`, at the end of a page as at its own. */
  private closeSpaced(table: Table, { edges }: RowLayout, index: number, sheet: Sheet) {
    const borders = table.props.borders ?? {};
    const [left, right] = this.outerSides(table, edges);
    const room = this.closing(table, index);
    if (room > 0) {
      const down: [number, number] = [sheet.y, sheet.y + room];
      drawSide(borders.left, 'left', false, left, down, [false, true], sheet.ops);
      drawSide(borders.right, 'right', false, right, down, [false, true], sheet.ops);
      sheet.y += room;
    }
    drawSide(borders.bottom, 'bottom', false, sheet.y - thicknessOf(borders.bottom), [left, right + thicknessOf(borders.right)], [!!borders.left, !!borders.right], sheet.ops);
  }

  /** Draws the border below a row, whose bottom edge is at `bottom`. */
  private drawFoot(table: Table, layout: RowLayout, row: RowBox, bottom: number, rules: RowRule[], isLast: boolean, ops: Layered[]) {
    for (const { from, to, border } of rules) drawBorder(border, false, bottom - row.below, layout.edges[from], layout.edges[to], !isLast, ops);
  }

  /**
   * Sets the rows of a table inside a cell from row `from` on, as many as
   * `room` holds. There, Word repeats no header rows, and passes over what
   * the rows ask about pages. `anywhere` is for the top of a page, where
   * something has to be set.
   */
  private innerRows(table: Table, layout: RowLayout, from: { index: number; current?: RowBox }, room: number, anywhere: boolean): { frame: FrameResult; rest: { index: number; current?: RowBox } | null } {
    const sheet: Sheet = { ops: [], anchors: [], top: 0, y: 0 };
    const stack = this.stackRows(table, layout, sheet);
    const { rows } = layout;
    let rest: { index: number; current?: RowBox } | null = null;

    // Since Word 2013 header rows do not stay behind without the first row below them.
    const first = rows.findIndex((row) => !row.header);
    if (!anywhere && from.index === 0 && first > 0 && this.doc.settings.compatibility >= 15) {
      const left = room - this.closing(table, first) - rows.slice(0, first).reduce((sum, row) => sum + row.height, 0);
      const fits = rows[first].least <= left + 0.01 || (this.maySplit(table, first) && this.splitRow({ ...rows[first], height: rows[first].least }, left, layout.margins) !== null);
      if (!fits) rest = from;
    }

    for (let index = from.index; index < rows.length && !rest; index++) {
      const given = index === from.index ? from.current : undefined;
      const current = stack.opening(given ?? { ...rows[index], height: rows[index].least }, index);
      const height = stack.grown(current, index);
      const alone = anywhere && index === from.index;
      const free = room - sheet.y - this.closing(table, index);
      if (height > free + 0.01) {
        if (alone || this.maySplit(table, index)) {
          const tail = stack.split(current, index, free, false) ?? (alone ? stack.split(current, index, free, true) : null);
          if (tail) rest = { index, current: tail };
        }
        if (!rest && !alone) rest = { index, current: index === from.index ? given : stack.carry(current, index) };
      }
      if (!rest) stack.add({ ...current, height }, index);
    }
    stack.closeRow();

    const divided = new Map<string, ReturnType<InnerTable['divide']>>();
    const frame: FrameResult = {
      height: sheet.y,
      ops: sheet.ops,
      bands: sheet.ops.map(() => 0),
      anchors: sheet.anchors,
      marks: [],
      spans: [],
      starts: [0],
      tables: [
        {
          top: 0,
          bottom: sheet.y,
          divide: (limit, forced) => {
            // Asked more than once for the same page, at every level of tables in tables.
            const key = `${limit} ${forced}`;
            let parts = divided.get(key);
            if (parts === undefined) {
              const head = this.innerRows(table, layout, from, limit, forced);
              parts = !head.rest || head.frame.height === 0 ? null : { head: head.frame, tail: this.innerRows(table, layout, head.rest, Infinity, true).frame };
              divided.set(key, parts);
            }
            return parts;
          },
        },
      ],
    };
    return { frame, rest };
  }

  /** Sets the rows of a table below one another on a sheet, from where it stands. */
  private stackRows(table: Table, layout: RowLayout, sheet: Sheet) {
    const { margins, edges } = layout;
    /** The row last drawn, whose lower border waits for what comes below it. */
    let drawn: { row: RowBox; index: number } | null = null;
    let firstOnPage = true;
    /** The merged cells passing the rows drawn on this page. */
    let held: HeldCell[] = [];

    const closeRow = (next?: number) => {
      if (drawn && !table.props.cellSpacing) this.drawFoot(table, layout, drawn.row, sheet.y, layout.between(drawn.index, next), next === undefined, sheet.ops);
      else if (drawn && next === undefined) this.closeSpaced(table, layout, drawn.index, sheet);
      drawn = null;
    };
    /** Draws merged cells down to where the page's rows have come. */
    const release = (cells: HeldCell[], below: number) => {
      const ground: Ground = {};
      for (const cell of cells.sort((a, b) => a.box.column - b.box.column)) {
        const { box, y, above, at } = cell;
        const ops: Layered[] = [];
        const area = { y, above, height: sheet.y - y, below };
        if (table.props.cellSpacing) this.drawSpacedCell(table, edges, margins, box, area, ops, sheet.anchors);
        else this.drawCell(table, edges, margins, box, area, ops, sheet.anchors, ground);
        sheet.ops.splice(at, 0, ...ops);
        for (const other of [...held, ...cells]) if (other.at > at || (other.at === at && other.box.column > box.column)) other.at += ops.length;
      }
    };
    const drawPart = (row: RowBox, index: number) => {
      const { y } = sheet;
      this.drawRow(table, { ...layout, rows: [row] }, 0, y, sheet.ops, sheet.anchors, firstOnPage, index, (box) =>
        held.push({ box, end: index + box.rowSpan - 1, y, above: row.above, at: sheet.ops.length }),
      );
      sheet.y += row.height;
      drawn = { row, index };
    };
    const needed = (row: RowBox, cells: Pick<HeldCell, 'box' | 'y' | 'above'>[]) =>
      Math.max(row.height, ...cells.map(({ box, y, above }) => above + padding(box, margins) + box.frame.height + row.below - (sheet.y - y)));

    /** With cell spacing, the room above the text in a row that opens a page. */
    const apart = (index: number) => layout.rows[index].above + (index > 0 ? thicknessOf(table.props.borders?.top) : 0);

    return {
      closeRow,
      /** The height a row needs for the merged cells that end in it. */
      grown: (row: RowBox, index: number) => needed(row, held.filter((cell) => cell.end === index)),
      /** The height it needs for all of them, ending in it or not. */
      filled: (row: RowBox, index: number) =>
        needed(row, [...held.filter((cell) => cell.end > index), ...row.boxes.filter((box) => box.rowSpan > 1).map((box) => ({ box, y: sheet.y, above: row.above }))]),
      /** A row that opens a page makes room for the table's top border there. */
      opening: (row: RowBox, index: number): RowBox => {
        if (table.props.cellSpacing) {
          // The rest of a split row has that room already. Below repeated
          // header rows it keeps it, but only since Word 2013.
          if (!firstOnPage && this.doc.settings.compatibility >= 15) return row;
          const above = firstOnPage ? apart(index) : layout.rows[index].above;
          return { ...row, above, height: row.height + above - row.above };
        }
        if (!firstOnPage) return row;
        if (row.above > 0) return row;
        const above = Math.max(0, ...row.top.map((rule) => thickness(rule.border)));
        return { ...row, above, height: row.height + above };
      },
      /** The next row comes first on a new page. */
      turn: () => {
        firstOnPage = true;
      },
      /** Sets the header rows once more, above the row `next`. */
      repeat: (headers: RowBox[], next: RowBox) => {
        for (const row of headers) {
          const index = layout.rows.indexOf(row);
          closeRow(index);
          this.drawRow(table, layout, index, sheet.y, sheet.ops, sheet.anchors, firstOnPage);
          sheet.y += row.height;
          drawn = { row, index };
          firstOnPage = false;
        }
        // Measured: below repeated rows, only the next row's own border takes room.
        const last = headers[headers.length - 1];
        if (last && !table.props.cellSpacing) {
          sheet.y += next.inner - last.below;
          drawn = { row: { ...last, below: next.inner }, index: layout.rows.indexOf(last) };
        }
      },
      /** Sets what fits in `room` of a row, and returns the rest of it. Null when it does not split. */
      split: (current: RowBox, index: number, room: number, anywhere: boolean): RowBox | null => {
        const split = this.splitRow(current, room, margins, index, held, sheet.y, table.props.cellSpacing ? apart(index) : 0, anywhere);
        if (!split) return null;
        closeRow(index);
        held = [];
        drawPart(split.head, index);
        release(split.passing, split.head.below);
        return split.tail;
      },
      /** Leaves a row to the next page. Merged cells that pass it keep above what fits there. */
      carry: (row: RowBox, index: number): RowBox => {
        let current = row;
        const below = drawn?.row.below ?? 0;
        const passing = held;
        held = [];
        const heads: HeldCell[] = [];
        for (const cell of passing) {
          const { box, y, above, end } = cell;
          const room = sheet.y - y - above - below - padding(box, margins);
          const kept = cutFrame(box.frame, room);
          const cut = kept.cut > 0 || y > sheet.top + 0.01 ? kept : cutFrame(box.frame, room, true);
          heads.push({ ...cell, box: { ...box, frame: frameHead(box.frame, cut) } });
          const tail = continued(box, cut, end - index + 1);
          const height = tail.rowSpan > 1 ? 0 : current.above + padding(box, margins) + tail.frame.height + current.below;
          current = { ...current, boxes: [...current.boxes, tail].sort((a, b) => a.column - b.column), height: Math.max(current.height, height) };
        }
        release(heads, below);
        return current;
      },
      /** Sets a row that fits. */
      add: (row: RowBox, index: number) => {
        closeRow(index);
        drawPart(row, index);
        const ended = held.filter((cell) => cell.end <= index);
        held = held.filter((cell) => cell.end > index);
        release(ended, row.below);
        firstOnPage = false;
      },
    };
  }

  /**
   * Splits a row at the page's end: each cell keeps the lines that fit in
   * `room`, cut only between lines and never through a picture, and the
   * rest continues on the next page. The merged cells that pass it (`held`,
   * with the row at `y`) are cut there too. Null when nothing of it fits.
   * On a page of its own, `anywhere`, even paragraphs kept in one piece split.
   */
  private splitRow(row: RowBox, room: number, margins: CellMargins, index = 0, held: HeldCell[] = [], y = 0, apart = 0, anywhere = false): { head: RowBox; tail: RowBox; passing: HeldCell[] } | null {
    // Higher than a page, the height asked for cannot be had.
    const floor = row.floor <= this.page.bodyBottom - this.page.bodyTop ? row.floor : 0;
    if (floor > room + 0.01) return null;
    const whole = row.height <= room + 0.01;
    const measured = [
      ...row.boxes.map((box) => ({ box, held: undefined, offset: 0, above: row.above, last: box.rowSpan === 1 })),
      ...held.map((cell) => ({ box: cell.box, held: cell, offset: y - cell.y, above: cell.above, last: cell.end === index })),
    ].map((part) => {
      const frame = part.above + padding(part.box, margins) + row.below - part.offset;
      return { ...part, cut: cutFrame(part.box.frame, room - frame, anywhere), frame };
    });
    // One that goes on below this row has no say in how high its part here is.
    const reach = Math.max(whole ? row.height : floor, ...measured.filter((part) => part.last && !part.held).map(({ frame, cut }) => frame + cut.height));
    const cuts = measured.map((part) => (part.last ? part : { ...part, cut: cutFrame(part.box.frame, reach - part.frame, anywhere) }));
    // Word splits a row only when every cell with text keeps some of it on
    // this page; otherwise the whole row moves on. A merged cell only counts
    // in its last row.
    const ending = cuts.filter((part) => part.last);
    if (!ending.every(({ box, cut }) => cut.cut > 0.01 || box.frame.marks.length === 0)) return null;
    // One that is only too high for the page, not its text, does not split.
    const parted = ending.filter(({ box, cut }) => cut.cut < box.frame.height - 0.01);
    if (!parted.some((part) => whole || !part.held)) return null;

    const head: RowBox = {
      ...row,
      boxes: cuts.filter((part) => !part.held).map(({ box, cut }) => ({ ...box, frame: frameHead(box.frame, cut), rowSpan: 1 })),
      height: Math.max(reach, ...ending.map(({ frame, cut }) => frame + cut.height)),
    };
    const boxes = cuts
      .map(({ box, held, cut }) => continued(box, cut, held ? held.end - index + 1 : box.rowSpan))
      .sort((a, b) => a.column - b.column);
    // Only where cells stand apart does what is above them come back.
    const above = apart;
    const tail: RowBox = {
      ...row,
      above,
      boxes,
      height: Math.max(floor, above + row.below + Math.max(0, ...boxes.filter((box) => box.rowSpan === 1).map((box) => box.frame.height + padding(box, margins)))),
    };
    const passing = cuts.flatMap(({ box, held, cut }) => (held ? [{ ...held, box: { ...box, frame: frameHead(box.frame, cut) } }] : []));
    return { head, tail, passing };
  }

  private flowTable(table: Table, left: number, width: number, siblings: Block[], place: number) {
    const next = siblings[place + 1];
    const modern = this.doc.settings.compatibility >= 15;
    const starts = table.rows.flatMap((_, index) => (this.startsPage(table, index) ? [index] : []));
    if (starts[0] === 0 && !this.atPageTop()) this.breakPage();
    const { section } = this.page;
    const reach = { page: { from: 0, to: section.width }, margin: { from: section.margins.left, to: section.width - section.margins.right } };
    const context = { ...this.context, pageNumber: this.page.number, reach };
    let layout = this.layoutRows(table, left, width, context);
    let headers = layout.rows.filter((row) => row.header);
    const { float } = table.props;
    const planned = this.foreseen.get(table);
    if (planned && planned.page !== this.page.index) {
      // The text around it moved it on to another page.
      this.foreseen.delete(table);
      this.unforeseen.add(table);
      this.again = planned.page;
      return;
    }
    /** Straight after one with the very same place, a floating table goes on where that one ends. */
    const before = siblings[place - 1];
    const joined = before?.kind === 'table' && samePlace(before, table) ? this.lastFloat : null;
    /** What is left of the page below the text the table is anchored in. */
    const room = () => planned?.room ?? (joined ? joined.room : this.page.bodyBottom - this.y);
    const top = () => planned?.top ?? (joined ? joined.end : float ? this.standsAt(table, layout, this.y, room()) : this.y);

    const beside = () => this.besideFloats(table, layout, this.page.exclusions, this.y, this.page.bodyBottom, left, width, context);
    if (!float) this.y = beside().y;

    // Since Word 2013 a table does not start with its header rows alone at
    // the foot of a page, not even where the row that follows them starts a
    // page of its own anyway. Before, a run of kept paragraphs that already
    // overflows its page takes the table's rows in as they come.
    const parted = modern && headers.length > 0 && starts.includes(headers.length);
    let adrift = !modern && this.adrift;
    const holds = () => this.tableStartsWithin(table, layout, room(), siblings, place, width, joined !== null);
    // Placed by the page or its margins it leaves its first row at least on
    // this page before Word 2013, however little room there is. Measured.
    const stays = float !== undefined && !modern && !this.placedByText(float);
    if (!planned && !stays && !this.atPageTop() && (parted || (!adrift && !holds()))) this.breakPage();
    const taken = room();
    // Where not even the first row of a floating table fits, it goes there on the next page.
    const forced = float !== undefined && this.atPageTop();
    const start = this.y;
    const page = this.page;
    const placed = !float
      ? beside()
      : joined
        ? { layout, y: top() }
        : this.apartFrom(table, layout, page.exclusions.filter((e) => e.table && e !== planned?.area), top(), left, width, context);
    // On the paper, also where its first row is higher than a page can hold.
    const kept = stays || (!modern && forced && layout.rows[0]?.height > page.bodyBottom - page.bodyTop);
    const from = kept ? Math.max(0, Math.min(placed.y, section.height - this.partWithin(table, placed.layout, taken))) : placed.y;
    layout = placed.layout;
    // As much of a floating table stands on the page as fitted below the text
    // it is anchored in, wherever it goes from there. Measured. Placed by the
    // page or its margins it may reach down into the margin before Word 2013.
    const lowest = !float ? Infinity : from + taken;
    const first = stays ? lowest : Math.min(lowest, page.bodyBottom);
    const foot = () => (this.page === page ? first : this.page.bodyBottom);
    /** How far down it stands on the page it starts on. */
    let reached = from;
    headers = layout.rows.filter((row) => row.header);
    this.y = from;

    const { margins, edges } = layout;
    const layouter = this;
    const stack = this.stackRows(table, layout, {
      get ops() {
        return layouter.page.ops;
      },
      get anchors() {
        return layouter.page.anchors;
      },
      get top() {
        return layouter.page.bodyTop;
      },
      get y() {
        return layouter.y;
      },
      set y(y) {
        layouter.y = y;
      },
    });
    /** On a page this table just broke to: nothing better to wait for. */
    let fresh = forced;
    /** Whether a row stands at the top of a page. A floating table may start as high without its text being there. */
    const highest = () => (!float || this.page !== page) && this.atPageTop();
    /** Whether the row `next` sits below the repeated header rows as it would without them. */
    const sitsBelow = (next: RowBox, index: number) => {
      const last = headers[headers.length - 1];
      const taken = headers.reduce((sum, row) => sum + row.height, 0) + (table.props.cellSpacing ? 0 : next.inner - last.below);
      const room = foot() - this.y - taken - this.closing(table, index);
      return next.height <= room + 0.01 || (this.maySplit(table, index) && !this.keepsNext(table, index) && this.splitRow(next, room, margins) !== null);
    };
    const newPage = (header: boolean, next: RowBox, index: number) => {
      stack.closeRow();
      if (this.page === page) reached = this.y - (modern ? 0 : (layout.rows[layout.rows.length - 1]?.below ?? 0));
      this.breakPage();
      stack.turn();
      fresh = true;
      // Header rows repeat at the top of each continuation page. Since Word
      // 2013 they make way for a row in one piece that is too high with them.
      // Those that take a whole page are never repeated.
      const tall = headers.reduce((sum, row) => sum + row.height, 0) > this.page.bodyBottom - this.page.bodyTop;
      if (header || headers.length === 0 || tall || (modern && !sitsBelow(next, index))) return;
      stack.repeat(headers, next);
    };

    layout.rows.forEach((row, index) => {
      const isLast = index === layout.rows.length - 1;
      let current: RowBox = { ...row, height: row.least };
      /** Moves the row to a new page. */
      const moveOn = () => {
        current = stack.carry(current, index);
        newPage(row.header, current, index);
      };
      if (index > 0 && starts.includes(index) && !fresh && !highest()) moveOn();

      const keeps = this.keepsNext(table, index);
      // Whether the table starts here was settled above, header rows and all.
      const settled = modern && index <= headers.length;
      const top = () => fresh || settled || highest();
      if (!keeps) adrift = false;
      else if (!adrift) {
        const holds = () => this.rowStartsWithin(table, layout, index, foot() - this.y, siblings, place, width);
        if (!top() && !holds()) moveOn();
        adrift = top() && !holds();
      }

      for (;;) {
        current = stack.opening(current, index);
        const room = foot() - this.y - this.closing(table, index);
        const height = stack.grown(current, index);
        if (height <= room + 0.01) {
          current = { ...current, height };
          break;
        }
        // At the top of a page there is no better place: what is still too
        // high for it splits, whatever keeps it in one piece.
        const alone = fresh || highest();
        // Since Word 2013 a row kept with the next only splits when a page is not enough for it.
        // Before it a header row never does, and runs off the page.
        if (alone ? modern || !row.header : this.maySplit(table, index) && !(keeps && modern && !top())) {
          const tail = stack.split(current, index, room, false) ?? (alone ? stack.split(current, index, room, true) : null);
          if (tail) {
            newPage(row.header, tail, index);
            current = tail;
            continue;
          }
        }
        if (stays && index === 0 && this.page === page) {
          current = { ...current, height };
          break;
        }
        // Taller than a page and unsplittable: it goes where it is. A floating
        // table may only just have begun, low on a page: not beyond its edge.
        const lost = forced && this.page === page && !this.atPageTop() && this.y + height > this.page.section.height;
        if (alone && !lost) {
          current = { ...current, height };
          break;
        }
        moveOn();
      }

      // Before Word 2013 a merged cell stayed whole above a row that starts a
      // page of its own, or is taken there by the one after it.
      if (!modern && !isLast && !adrift) {
        const height = stack.filled(current, index);
        const room = foot() - this.y - this.closing(table, index);
        const follows = () => this.keepsNext(table, index + 1) && !this.rowStartsWithin(table, layout, index + 1, room - current.height, siblings, place, width);
        if (height > current.height && height <= room + 0.01 && (starts.includes(index + 1) || follows())) current = { ...current, height };
      }

      stack.add(current, index);
      fresh = false;
    });
    stack.closeRow();
    this.adrift = adrift;

    if (!float) {
      this.previous = null;
      return;
    }

    // The text goes on from where the table is anchored: above it as long as
    // lines fit there, then beside it, then below. If it ran over to another
    // page, from the top of that one.
    const areaFrom = (y0: number, y1: number): Exclusion => {
      const area = this.floatArea(table, edges, y0, y1);
      return joined ? { ...area, x0: Math.min(area.x0, joined.area.x0), x1: Math.max(area.x1, joined.area.x1) } : area;
    };
    const around = areaFrom(from, this.page === page ? this.y : reached);
    const end = this.y - (layout.rows[layout.rows.length - 1]?.below ?? 0);
    // Text is already set where it stands: the page is set again around it.
    if (!planned && !this.unforeseen.has(table) && start > page.bodyTop + 0.01 && around.y0 < start - 0.01 && around.x0 < left + width && around.x1 > left) {
      this.foreseen.set(table, { page: page.index, top: from, area: around, room: taken });
      this.again = page.index;
      return;
    }
    this.lastFloat = { end, area: around, room: foot() - end };
    if (this.page === page) {
      if (!planned) page.exclusions.push(around);
      this.y = start;
      return;
    }
    this.page.exclusions.push(areaFrom(this.page.bodyTop, this.y));
    this.y = this.page.bodyTop;
    this.previous = null;
  }

  /** What text keeps clear of around a floating table that stands from `top` to `bottom`. */
  private floatArea(table: Table, edges: number[], top: number, bottom: number): Exclusion {
    const { distance, apart } = table.props.float!;
    const [before, after] = this.outerHalves(table);
    return {
      x0: edges[0] - before - distance.left,
      x1: edges[edges.length - 1] + after + distance.right,
      y0: top - distance.top,
      y1: bottom + distance.bottom,
      side: 'bothSides',
      full: false,
      table: true,
      apart,
    };
  }

  /** The same table further to the right. */
  private aside(table: Table, left: number, width: number, context: LayoutContext, dx: number): RowLayout {
    const by = ({ from, to }: Range) => ({ from: from + dx, to: to + dx });
    return this.layoutRows(table, left + dx, width, { ...context, reach: context.reach && { page: by(context.reach.page), margin: by(context.reach.margin) } });
  }

  /** Where a table goes that has floating ones in its way: beside them as text would, if it has room there for its whole height, or else below. */
  private besideFloats(table: Table, layout: RowLayout, exclusions: Exclusion[], y: number, foot: number, left: number, width: number, context: LayoutContext): { layout: RowLayout; y: number } {
    const floats = exclusions.filter((e) => e.table);
    const { edges } = layout;
    const [before, after] = this.outerHalves(table);
    // Before Word 2013 it reaches out of the text by its left cell margin.
    const out = this.doc.settings.compatibility >= 15 ? 0 : (table.rows[0]?.cells[0]?.margins?.left ?? table.props.cellMargins?.left ?? 0);
    const total = edges[edges.length - 1] - edges[0] + before + after - out;
    for (;;) {
      const free = freeRanges(floats, y, Math.max(y + 1, Math.min(foot, y + heightOf(layout))), left, left + width);
      if (!free) return { layout, y };
      const room = free.ranges.find((range) => range.to - range.from >= total - 0.01);
      if (room) {
        const { align } = table.props;
        const [fromLeft, fromRight] = [room.from - left, room.to - left - width];
        const dx = align === 'center' ? (fromLeft + fromRight) / 2 : align === 'right' ? fromRight : fromLeft;
        return { layout: Math.abs(dx) < 0.01 ? layout : this.aside(table, left, width, context, dx), y };
      }
      y = Math.max(y + 0.01, free.clearAt);
    }
  }

  /** Where a floating table goes that may not overlap another: to the side it leans to, if it has room there, or else below. */
  private apartFrom(table: Table, layout: RowLayout, others: Exclusion[], y: number, left: number, width: number, context: LayoutContext): { layout: RowLayout; y: number } {
    const { distance, apart } = table.props.float!;
    for (const other of others) {
      if (!apart && !other.apart) continue;
      const area = this.floatArea(table, layout.edges, y, y + heightOf(layout));
      if (area.x0 > other.x1 - 0.01 || area.x1 < other.x0 + 0.01 || area.y0 > other.y1 - 0.01 || area.y1 < other.y0 + 0.01) continue;
      const dx = area.x0 < other.x0 - 0.01 ? other.x0 - area.x1 : other.x1 - area.x0;
      const fits = dx < 0 ? area.x0 + distance.left + dx > left - 0.01 : area.x1 - distance.right + dx < left + width + 0.01;
      if (fits) layout = this.aside(table, left, width, context, dx);
      else y = other.y1 + distance.top;
    }
    return { layout, y };
  }

  /** Whether a floating table goes by the paragraph after it. Before Word 2013, also where nothing is said of its height. */
  private placedByText({ vertAnchor, y, yAlign }: Float): boolean {
    return vertAnchor === 'text' || (this.doc.settings.compatibility < 15 && y === 0 && !yAlign);
  }

  /** Where the top of a floating table goes on a page whose text has come to `y`. Placed by the page, it does not run off its lower edge. */
  private floatTop(float: Float, height: number, y: number, { page, margin }: { page: Range; margin: Range }): number {
    if (this.placedByText(float)) return Math.max(page.from, y + float.y);
    const { from: upper, to: lower } = float.vertAnchor === 'page' ? page : margin;
    const top = float.yAlign === 'center' ? Math.max(upper, (upper + lower - height) / 2) : float.yAlign === 'bottom' ? Math.max(upper, lower - height) : upper + (float.yAlign ? 0 : float.y);
    // It keeps to the paper.
    return Math.max(page.from, Math.min(top, page.to - height));
  }

  /* ------------------------------------------------ floating objects */

  /**
   * Where a floating object goes, from what its position is relative to. In
   * a table cell (`cell`), Word lays the object out inside the cell: page and
   * margin positions count from the cell too.
   */
  anchorPosition(request: AnchorRequest, section: Section, cell?: { width: number }): { x: number; y: number } {
    if (request.fixed) return request.fixed;
    const { anchor } = request;
    const { effect } = anchor;
    const content = cell
      ? { left: 0, right: cell.width, top: 0, bottom: 0 }
      : {
          left: section.margins.left,
          right: section.width - section.margins.right,
          top: section.margins.top,
          bottom: section.height - section.margins.bottom,
        };
    const page = cell ? { width: cell.width, height: 0 } : { width: section.width, height: section.height };

    const h = anchor.h;
    let across = { from: content.left, to: content.right };
    if (h.from === 'page') across = { from: 0, to: page.width };
    else if (h.from === 'leftMargin') across = { from: 0, to: content.left };
    else if (h.from === 'rightMargin') across = { from: content.right, to: page.width };
    else if (h.from === 'character') across = { from: request.columnLeft, to: content.right };
    else if (h.from === 'column' || h.from === 'margin' || h.from === 'insideMargin' || h.from === 'outsideMargin') {
      across = { from: h.from === 'column' ? request.columnLeft : content.left, to: content.right };
    }
    let x: number;
    if (h.offset !== undefined) x = across.from + h.offset;
    else if (h.align === 'center') x = (across.from + across.to - anchor.width + effect.left - effect.right) / 2;
    else if (h.align === 'right' || h.align === 'outside') x = across.to - anchor.width - effect.right;
    else x = across.from + effect.left;

    const v = anchor.v;
    let down = { from: content.top, to: content.bottom };
    if (v.from === 'page') down = { from: 0, to: page.height };
    else if (v.from === 'paragraph') down = { from: request.paraTop, to: request.paraTop };
    else if (v.from === 'line') down = { from: request.lineTop, to: request.lineTop };
    else if (v.from === 'topMargin') down = { from: 0, to: content.top };
    else if (v.from === 'bottomMargin') down = { from: content.bottom, to: page.height };
    let y: number;
    if (v.offset !== undefined) y = down.from + v.offset;
    else if (v.align === 'center') y = (down.from + down.to - anchor.height + effect.top - effect.bottom) / 2;
    else if (v.align === 'bottom' || v.align === 'outside') y = down.to - anchor.height - effect.bottom;
    else y = down.from + effect.top;

    return { x, y };
  }

  placeAnchors(page: PageState) {
    for (const request of page.anchors) {
      const { anchor } = request;
      const { x, y } = this.anchorPosition(request, page.section);
      const layer = anchor.behind ? 0 : 2;
      for (const shape of anchor.shapes) this.drawShape(shape, x, y, layer, anchor.z, page.ops, page.number);
      if (anchor.link) page.ops.push({ layer, order: anchor.z, op: { kind: 'link', x, y, w: anchor.width, h: anchor.height, link: anchor.link } });
    }
  }

  private drawShape(shape: Shape, originX: number, originY: number, layer: 0 | 1 | 2, order: number, ops: Layered[], pageNumber?: number) {
    const x = originX + shape.x;
    const y = originY + shape.y;

    if (shape.kind === 'picture') {
      const { w, h, image, crop, rotation, flipH, flipV } = shape;
      if (rotation % 360 === 0 && !flipH && !flipV) ops.push({ layer, order, op: { kind: 'image', x, y, w, h, image, crop } });
      else ops.push({ layer, order, op: { kind: 'image', x: -w / 2, y: -h / 2, w, h, image, crop }, turn: turnTo(x + w / 2, y + h / 2, rotation, flipH, flipV) });
      return;
    }

    const { stroke } = shape;
    const box = { x, y, w: shape.w, h: shape.h, rot: shape.rotation, flipH: shape.flipH, flipV: shape.flipV };
    const map = place(box);
    const draw = (d: string, paint: Omit<Extract<DrawOp, { kind: 'path' }>, 'kind' | 'd'>) => {
      if (d) ops.push({ layer, order, op: { kind: 'path', d, ...paint } });
    };
    const filled = shape.fill && { fill: shape.fill.color, fillOpacity: shape.fill.opacity };
    const drawn = stroke && { stroke: stroke.color, strokeWidth: stroke.width, strokeOpacity: stroke.opacity };
    for (const { segments, open } of outline(shape.geometry, shape.w, shape.h)) {
      if (!open) {
        if (filled || drawn) draw(toSvg(segments, map), { ...filled, ...drawn, dash: stroke?.dash });
      } else if (stroke && drawn) {
        const ends = lineEnds(segments, stroke.width, stroke.head, stroke.tail);
        draw(toSvg(ends.line, map), { ...drawn, dash: stroke.dash });
        for (const head of ends.fills) draw(toSvg(head, map), { fill: stroke.color, fillOpacity: stroke.opacity });
        for (const head of ends.strokes) draw(toSvg(head, map), { ...drawn, cap: 1 satisfies LineCapStyle.Round });
      }
    }

    if (shape.text) {
      // The line is drawn astride the shape's edge; Word keeps the text off
      // its inner half too.
      const { insets, turn, blocks, anchor, grows } = shape.text;
      const edge = (stroke?.width ?? 0) / 2;
      let { l, t, r, b } = textRect(shape.geometry, shape.w, shape.h);
      if (shape.flipH && !turn.upright) [l, r] = [r, l];
      if (shape.flipV && !turn.upright) [t, b] = [b, t];
      const keep = { l: l + insets.left + edge, t: t + insets.top + edge, r: r + insets.right + edge, b: b + insets.bottom + edge };
      // Turned upright, the text keeps from the left what it kept from the top.
      const from = placeText(box, turn, uprightOnSide(box, turn) ? { l: keep.t, t: keep.l, r: keep.b, b: keep.r } : keep, true);
      const frame = this.frame(blocks, from.width, { pageNumber, vertical: turn.vertical !== 0, backdrop: shape.fill?.color });
      // The space after the last paragraph counts as text. Text taller than
      // its box starts at the top however it is anchored, and is cut off
      // where the box's inside ends. Measured in Word.
      const free = from.room - frame.height;
      const dy = free <= 0 ? 0 : anchor === 'center' ? free / 2 : anchor === 'bottom' ? free : 0;
      const clip = free < -0.5 && !grows ? { top: -insets.top - edge, bottom: from.room } : undefined;
      const turned = turnTo(from.x, from.y, from.angle);
      for (const layered of frame.ops) {
        const line = { ...moved(layered, 0, dy), layer, order: order + 0.5 };
        const cut = { ...line, clip: line.clip ?? clip };
        ops.push(from.angle === 0 ? moved(cut, from.x, from.y) : { ...cut, turn: cut.turn ? withinTurn(turned, cut.turn) : turned });
      }
    }
  }

  /* ------------------------------------------------- headers, footers */

  finishPages(): LaidOutPage[] {
    const total = this.pages.length;
    const out: LaidOutPage[] = [];

    for (const page of this.pages) {
      const section = page.section;
      const context = { pageNumber: page.number, totalPages: total, pageFormat: section.pageNumberFormat };

      const footer = this.chromeFrame(page, section.footers, true, context);
      if (footer) {
        const { frame, top } = footer;
        // Headers and footers sit beneath everything in the body, even
        // pictures set behind the text — a full-page cover image hides them.
        for (const layered of frame.ops) page.ops.push({ ...moved(layered, section.margins.left, top), layer: 0, order: CHROME_ORDER + layered.order });
        for (const request of frame.anchors) {
          page.anchors.push(shiftRequest(request, section.margins.left, top));
        }
      }

      const header = this.chromeFrame(page, section.headers, false, context);
      if (header) {
        const { frame, top } = header;
        for (const layered of frame.ops) page.ops.push({ ...moved(layered, section.margins.left, top), layer: 0, order: CHROME_ORDER + layered.order });
        for (const request of frame.anchors) {
          page.anchors.push(shiftRequest(request, section.margins.left, top));
        }
      }

      this.placeAnchors(page);
      out.push({ width: section.width, height: section.height, ops: page.ops });
    }

    return out;
  }
}

export type { Inline };
