/**
 * Formatting properties and how Word resolves them.
 *
 * A run's final look is the merge, in order, of: document defaults → table
 * style → paragraph style chain → character style chain → direct formatting.
 * Paragraphs follow the same order, with a list level's indents slotted in just
 * before the properties that name the list, in a style or on the paragraph
 * itself. Getting this order right
 * is most of what makes the output look like Word: the body text of the test
 * report is Arial 12 at 1.5 spacing purely through the "List Paragraph" style
 * and the table text is single-spaced purely through "Table Grid".
 */

import type { Link } from './links';
import { attr, child, children, num, parseXml, path, toggle, twips, val } from './xml';

/* ==========================================================================
   Property shapes
   ========================================================================== */

export interface RunProps {
  /** Set on the text of a link, by the document and not by any style. */
  link?: Link;
  /** Bookmarks that start at this text. */
  bookmarks?: string[];
  font?: string;
  /** Theme font slot, resolved against the theme when the font is needed. */
  fontTheme?: string;
  bold?: boolean;
  italic?: boolean;
  /** Points. */
  size?: number;
  /** 'auto', like none at all: black, or white on a dark ground. */
  color?: string;
  underline?: string;
  /** Where it differs from the text's. */
  underlineColor?: string;
  strike?: boolean;
  doubleStrike?: boolean;
  caps?: boolean;
  smallCaps?: boolean;
  vertAlign?: 'superscript' | 'subscript' | 'baseline';
  /** Points the text is raised (negative: lowered), at its full size. */
  position?: number;
  highlight?: string;
  shading?: string;
  /** Extra space after each character, points. */
  spacing?: number;
  /** The size, in points, from which the font's kerning is used; 0 never. */
  kern?: number;
  vanish?: boolean;
  styleId?: string;
}

export interface TabStop {
  /** Points from the text column's left edge. */
  pos: number;
  align: 'left' | 'center' | 'right' | 'decimal' | 'bar' | 'clear';
  leader: 'none' | 'dot' | 'hyphen' | 'underscore' | 'middleDot' | 'heavy';
}

export interface BorderLine {
  style: string;
  /** Points. */
  width: number;
  /** Distance from text, points. */
  space: number;
  color: string;
  /** The colour is Word's to choose. */
  auto?: boolean;
}

export interface ParaProps {
  styleId?: string;
  align?: 'left' | 'center' | 'right' | 'both' | 'distribute';
  indLeft?: number;
  indRight?: number;
  /** Positive first-line indent, negative hanging. */
  firstLine?: number;
  before?: number;
  after?: number;
  beforeAuto?: boolean;
  afterAuto?: boolean;
  /** Line spacing value: 240ths of a line for auto, points otherwise. */
  line?: number;
  lineRule?: 'auto' | 'exact' | 'atLeast';
  contextual?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  pageBreakBefore?: boolean;
  widowControl?: boolean;
  tabs?: TabStop[];
  numId?: string;
  ilvl?: number;
  /** Null where a style's border is taken away. */
  borders?: Partial<Record<'top' | 'bottom' | 'left' | 'right' | 'between', BorderLine | null>>;
  shading?: string;
  outlineLvl?: number;
}

export interface TableBorders {
  top?: BorderLine | null;
  bottom?: BorderLine | null;
  left?: BorderLine | null;
  right?: BorderLine | null;
  insideH?: BorderLine | null;
  insideV?: BorderLine | null;
}

export interface CellMargins {
  top?: number;
  bottom?: number;
  left?: number;
  right?: number;
}

/** A width a table or cell asks for: points, or a part (0–1) of what it is in. Zero leaves it to the content. */
export interface TableWidth {
  type: 'points' | 'pct';
  value: number;
}

export interface TableProps {
  styleId?: string;
  width?: TableWidth;
  /** Fixed column widths, whatever the cells hold. */
  fixed?: boolean;
  borders?: TableBorders;
  cellMargins?: CellMargins;
  indent?: number;
  align?: 'left' | 'center' | 'right';
  shading?: string;
  /** Space around every cell (tblCellSpacing), points: each cell gets its own border box. */
  cellSpacing?: number;
  /** Which of its style's parts (tblLook) the table shows. */
  look?: TableLook;
  /** Where a floating table goes: offset or alignment, from the text, the margins or the page. Points. */
  float?: { x: number; y: number; xAlign?: string; yAlign?: string; apart: boolean; horzAnchor: string; vertAnchor: string; distance: { top: number; right: number; bottom: number; left: number } };
}

export interface TableLook {
  firstRow: boolean;
  lastRow: boolean;
  firstCol: boolean;
  lastCol: boolean;
  rowBands: boolean;
  colBands: boolean;
}

/** What a table style says about cells: all of them, or those of one part of the table. */
export interface CellFormat {
  borders?: TableBorders;
  /** Null where a weaker format's shading is taken away. */
  shading?: string | null;
  margins?: CellMargins;
  vAlign?: 'top' | 'center' | 'bottom';
}

export interface TablePart {
  para?: ParaProps;
  run?: RunProps;
  cell?: CellFormat;
  /** Least height of its rows, points. */
  height?: number;
}

/**
 * The parts of a table a style can format apart, the weakest first. Measured
 * in Word, which departs from the specification: banded columns win over
 * banded rows, and rows over columns.
 */
export const TABLE_PARTS = [
  'band2Horz',
  'band1Horz',
  'band2Vert',
  'band1Vert',
  'lastCol',
  'firstCol',
  'lastRow',
  'firstRow',
  'seCell',
  'swCell',
  'neCell',
  'nwCell',
] as const;

export type TablePartName = (typeof TABLE_PARTS)[number];

export interface TableStyle {
  table: TableProps;
  para: ParaProps;
  run: RunProps;
  cell: CellFormat;
  parts: Partial<Record<TablePartName, TablePart>>;
  /** Rows and columns in a band; none where the style does not say. */
  rowBand: number;
  colBand: number;
}

/* ==========================================================================
   Merging
   ========================================================================== */

export function mergeRun(...layers: (RunProps | undefined)[]): RunProps {
  const out: RunProps = {};
  for (const layer of layers) {
    if (!layer) continue;
    for (const [key, value] of Object.entries(layer)) {
      if (value !== undefined) (out as Record<string, unknown>)[key] = value;
    }
    // An explicit font overrides an inherited theme slot and vice versa.
    if (layer.font !== undefined) out.fontTheme = layer.fontTheme;
    if (layer.fontTheme !== undefined && layer.font === undefined) out.font = undefined;
  }
  return out;
}

export function mergePara(...layers: (ParaProps | undefined)[]): ParaProps {
  const out: ParaProps = {};
  for (const layer of layers) {
    if (!layer) continue;
    for (const [key, value] of Object.entries(layer)) {
      if (value === undefined) continue;
      if (key === 'tabs') {
        out.tabs = mergeTabs(out.tabs, value as TabStop[]);
      } else if (key === 'borders') {
        out.borders = { ...out.borders, ...(value as ParaProps['borders']) };
      } else {
        (out as Record<string, unknown>)[key] = value;
      }
    }
  }
  return out;
}

/** Tab stops accumulate down the style chain; `clear` removes an inherited one. */
function mergeTabs(base: TabStop[] | undefined, next: TabStop[]): TabStop[] {
  const result = [...(base ?? [])];
  for (const tab of next) {
    const index = result.findIndex((existing) => Math.abs(existing.pos - tab.pos) < 0.5);
    if (index >= 0) result.splice(index, 1);
    if (tab.align !== 'clear') result.push(tab);
  }
  return result.sort((a, b) => a.pos - b.pos);
}

export function mergeTable(...layers: (TableProps | undefined)[]): TableProps {
  const out: TableProps = {};
  for (const layer of layers) {
    if (!layer) continue;
    if (layer.styleId !== undefined) out.styleId = layer.styleId;
    if (layer.borders) out.borders = { ...out.borders, ...layer.borders };
    if (layer.cellMargins) out.cellMargins = { ...out.cellMargins, ...layer.cellMargins };
    if (layer.width !== undefined) out.width = layer.width;
    if (layer.fixed !== undefined) out.fixed = layer.fixed;
    if (layer.indent !== undefined) out.indent = layer.indent;
    if (layer.align !== undefined) out.align = layer.align;
    if (layer.shading !== undefined) out.shading = layer.shading;
    if (layer.float !== undefined) out.float = layer.float;
    if (layer.cellSpacing !== undefined) out.cellSpacing = layer.cellSpacing;
    if (layer.look !== undefined) out.look = layer.look;
  }
  return out;
}

export function mergeCell(...layers: (CellFormat | undefined)[]): CellFormat {
  const out: CellFormat = {};
  for (const layer of layers) {
    if (!layer) continue;
    if (layer.borders) out.borders = { ...out.borders, ...layer.borders };
    if (layer.margins) out.margins = { ...out.margins, ...layer.margins };
    if (layer.shading !== undefined) out.shading = layer.shading;
    if (layer.vAlign !== undefined) out.vAlign = layer.vAlign;
  }
  return out;
}

/* ==========================================================================
   Parsing
   ========================================================================== */

/** As Word's own PDF export writes them. */
const HIGHLIGHT: Record<string, string> = {
  none: '',
  yellow: '#FFFF00',
  green: '#00FF00',
  cyan: '#00FFFF',
  magenta: '#FF00FF',
  blue: '#0000FF',
  red: '#FF0000',
  darkBlue: '#00008B',
  darkCyan: '#008B8B',
  darkGreen: '#006400',
  darkMagenta: '#800080',
  darkRed: '#8B0000',
  darkYellow: '#808000',
  darkGray: '#A9A9A9',
  lightGray: '#D3D3D3',
  black: '#000000',
  white: '#FFFFFF',
};

function color(value: string | null): string | undefined {
  if (!value || value === 'auto') return undefined;
  return /^[0-9a-f]{6}$/i.test(value) ? `#${value.toUpperCase()}` : undefined;
}

export function parseRunProps(rPr: Element | undefined): RunProps | undefined {
  if (!rPr) return undefined;
  const props: RunProps = {};

  const fonts = child(rPr, 'rFonts');
  if (fonts) {
    const font = attr(fonts, 'ascii') ?? attr(fonts, 'hAnsi');
    const theme = attr(fonts, 'asciiTheme') ?? attr(fonts, 'hAnsiTheme');
    if (font) props.font = font;
    else if (theme) props.fontTheme = theme;
  }

  props.bold = toggle(child(rPr, 'b'));
  props.italic = toggle(child(rPr, 'i'));
  const size = num(val(child(rPr, 'sz')));
  if (size !== undefined) props.size = size / 2;

  const colorElement = child(rPr, 'color');
  if (colorElement) props.color = color(val(colorElement)) ?? (val(colorElement) === 'auto' ? 'auto' : undefined);

  const underline = child(rPr, 'u');
  if (underline) {
    props.underline = val(underline) ?? 'single';
    props.underlineColor = color(attr(underline, 'color'));
  }
  props.strike = toggle(child(rPr, 'strike'));
  props.doubleStrike = toggle(child(rPr, 'dstrike'));
  props.caps = toggle(child(rPr, 'caps'));
  props.smallCaps = toggle(child(rPr, 'smallCaps'));
  props.vanish = toggle(child(rPr, 'vanish'));

  const vertAlign = val(child(rPr, 'vertAlign'));
  if (vertAlign === 'superscript' || vertAlign === 'subscript' || vertAlign === 'baseline') props.vertAlign = vertAlign;

  const position = num(val(child(rPr, 'position')));
  if (position !== undefined) props.position = position / 2;

  const highlight = val(child(rPr, 'highlight'));
  if (highlight) props.highlight = HIGHLIGHT[highlight];

  const shd = child(rPr, 'shd');
  if (shd) props.shading = shadingColor(shd);

  const spacing = num(val(child(rPr, 'spacing')));
  if (spacing !== undefined) props.spacing = spacing / 20;

  const kern = num(val(child(rPr, 'kern')));
  if (kern !== undefined) props.kern = kern / 2;

  const style = val(child(rPr, 'rStyle'));
  if (style) props.styleId = style;

  return props;
}

function parseBorder(element: Element | undefined): BorderLine | null | undefined {
  if (!element) return undefined;
  const style = val(element) ?? 'single';
  if (style === 'nil' || style === 'none') return null;
  return {
    style,
    width: Math.max(0.25, (num(attr(element, 'sz')) ?? 4) / 8),
    space: num(attr(element, 'space')) ?? 0,
    color: color(attr(element, 'color')) ?? '#000000',
    auto: !color(attr(element, 'color')),
  };
}

function parseTabs(tabs: Element | undefined): TabStop[] | undefined {
  if (!tabs) return undefined;
  return children(tabs, 'tab').map((tab) => {
    const align = (val(tab) ?? 'left') as string;
    return {
      pos: (num(attr(tab, 'pos')) ?? 0) / 20,
      align: (align === 'start' ? 'left' : align === 'end' ? 'right' : align === 'num' ? 'left' : align) as TabStop['align'],
      leader: ((attr(tab, 'leader') as TabStop['leader'] | null) ?? 'none'),
    };
  });
}

export function parseParaProps(pPr: Element | undefined): ParaProps | undefined {
  if (!pPr) return undefined;
  const props: ParaProps = {};

  const style = val(child(pPr, 'pStyle'));
  if (style) props.styleId = style;

  const jc = val(child(pPr, 'jc'));
  if (jc) {
    props.align =
      jc === 'start' || jc === 'left'
        ? 'left'
        : jc === 'end' || jc === 'right'
          ? 'right'
          : jc === 'center'
            ? 'center'
            : jc === 'distribute'
              ? 'distribute'
              : 'both';
  }

  const ind = child(pPr, 'ind');
  if (ind) {
    const left = num(attr(ind, 'left') ?? attr(ind, 'start'));
    const right = num(attr(ind, 'right') ?? attr(ind, 'end'));
    const firstLine = num(attr(ind, 'firstLine'));
    const hanging = num(attr(ind, 'hanging'));
    if (left !== undefined) props.indLeft = left / 20;
    if (right !== undefined) props.indRight = right / 20;
    if (hanging !== undefined) props.firstLine = -hanging / 20;
    else if (firstLine !== undefined) props.firstLine = firstLine / 20;
  }

  const spacing = child(pPr, 'spacing');
  if (spacing) {
    const before = num(attr(spacing, 'before'));
    const after = num(attr(spacing, 'after'));
    const line = num(attr(spacing, 'line'));
    if (before !== undefined) props.before = before / 20;
    if (after !== undefined) props.after = after / 20;
    if (attr(spacing, 'beforeAutospacing') !== null) props.beforeAuto = attr(spacing, 'beforeAutospacing') !== '0';
    if (attr(spacing, 'afterAutospacing') !== null) props.afterAuto = attr(spacing, 'afterAutospacing') !== '0';
    if (line !== undefined) {
      const rule = (attr(spacing, 'lineRule') ?? 'auto') as ParaProps['lineRule'];
      props.lineRule = rule;
      props.line = rule === 'auto' ? line : line / 20;
    }
  }

  props.contextual = toggle(child(pPr, 'contextualSpacing'));
  props.keepNext = toggle(child(pPr, 'keepNext'));
  props.keepLines = toggle(child(pPr, 'keepLines'));
  props.pageBreakBefore = toggle(child(pPr, 'pageBreakBefore'));
  props.widowControl = toggle(child(pPr, 'widowControl'));
  props.tabs = parseTabs(child(pPr, 'tabs'));

  const numPr = child(pPr, 'numPr');
  if (numPr) {
    const numId = val(child(numPr, 'numId'));
    const ilvl = num(val(child(numPr, 'ilvl')));
    if (numId !== null) props.numId = numId;
    if (ilvl !== undefined) props.ilvl = ilvl;
  }

  const pBdr = child(pPr, 'pBdr');
  if (pBdr) {
    const borders: ParaProps['borders'] = {};
    for (const side of ['top', 'bottom', 'left', 'right', 'between'] as const) {
      const border = parseBorder(child(pBdr, side));
      if (border !== undefined) borders[side] = border;
    }
    props.borders = borders;
  }

  const shd = child(pPr, 'shd');
  if (shd) props.shading = shadingColor(shd);

  const outline = num(val(child(pPr, 'outlineLvl')));
  if (outline !== undefined) props.outlineLvl = outline;

  return props;
}

export function parseTableBorders(element: Element | undefined): TableBorders | undefined {
  if (!element) return undefined;
  const out: TableBorders = {};
  for (const [side, alias] of [
    ['top', 'top'],
    ['bottom', 'bottom'],
    ['left', 'start'],
    ['right', 'end'],
    ['insideH', 'insideH'],
    ['insideV', 'insideV'],
  ] as const) {
    const border = parseBorder(child(element, side) ?? child(element, alias));
    if (border !== undefined) out[side] = border;
  }
  return out;
}

export function parseCellMargins(element: Element | undefined): CellMargins | undefined {
  if (!element) return undefined;
  const read = (name: string, alias: string) => {
    const node = child(element, name) ?? child(element, alias);
    if (!node) return undefined;
    const type = attr(node, 'type');
    const value = num(attr(node, 'w'));
    if (value === undefined || (type && type !== 'dxa')) return undefined;
    return value / 20;
  };
  // Sides left out keep what the table or its style says.
  const margins: CellMargins = {};
  for (const [side, alias] of [['top', 'top'], ['bottom', 'bottom'], ['left', 'start'], ['right', 'end']] as const) {
    const value = read(side, alias);
    if (value !== undefined) margins[side] = value;
  }
  return margins;
}

export function parseCellFormat(tcPr: Element | undefined): CellFormat | undefined {
  if (!tcPr) return undefined;
  const shd = child(tcPr, 'shd');
  const vAlign = val(child(tcPr, 'vAlign'));
  return {
    borders: parseTableBorders(child(tcPr, 'tcBorders')),
    // Without a fill it clears what the style gives; "nil" leaves that as it is.
    shading: shd && val(shd) !== 'nil' ? shadingColor(shd) ?? null : undefined,
    margins: parseCellMargins(child(tcPr, 'tcMar')),
    vAlign: vAlign === null ? undefined : vAlign === 'center' || vAlign === 'bottom' ? vAlign : 'top',
  };
}

function parseTablePart(node: Element): TablePart {
  const height = num(val(path(node, 'trPr', 'trHeight')));
  const cell = parseCellFormat(child(node, 'tcPr'));
  const margins = parseCellMargins(path(node, 'tblPr', 'tblCellMar'));
  return {
    para: parseParaProps(child(node, 'pPr')),
    run: parseRunProps(child(node, 'rPr')),
    cell: margins ? mergeCell({ margins }, cell) : cell,
    height: height === undefined ? undefined : height / 20,
  };
}

/** Which parts of its style a table shows: flags by name, or the older bits. */
export function parseLook(element: Element | undefined): TableLook {
  const names = ['firstRow', 'lastRow', 'firstColumn', 'lastColumn', 'noHBand', 'noVBand'];
  const named = names.map((name) => attr(element, name));
  const bits = parseInt(val(element) ?? '04A0', 16) || 0;
  const flags = named.some((flag) => flag !== null)
    ? // Measured: a flag left out next to others counts as set.
      named.map((flag) => flag === null || !['0', 'false', 'off'].includes(flag))
    : [0x20, 0x40, 0x80, 0x100, 0x200, 0x400].map((bit) => (bits & bit) !== 0);
  const [firstRow, lastRow, firstCol, lastCol, noRowBands, noColBands] = flags;
  return { firstRow, lastRow, firstCol, lastCol, rowBands: !noRowBands, colBands: !noColBands };
}

export function parseTableWidth(element: Element | undefined): TableWidth | undefined {
  if (!element) return undefined;
  const written = attr(element, 'w') ?? '0';
  const type = attr(element, 'type') ?? 'dxa';
  if (written.endsWith('%')) return { type: 'pct', value: (parseFloat(written) || 0) / 100 };
  if (type === 'pct') return { type: 'pct', value: (num(written) ?? 0) / 5000 };
  return { type: 'points', value: type === 'dxa' ? (num(written) ?? 0) / 20 : 0 };
}

export function parseTableProps(tblPr: Element | undefined): TableProps | undefined {
  if (!tblPr) return undefined;
  const props: TableProps = {};
  const style = val(child(tblPr, 'tblStyle'));
  if (style) props.styleId = style;
  props.borders = parseTableBorders(child(tblPr, 'tblBorders'));
  props.cellMargins = parseCellMargins(child(tblPr, 'tblCellMar'));
  props.width = parseTableWidth(child(tblPr, 'tblW'));
  const layout = child(tblPr, 'tblLayout');
  if (layout) props.fixed = attr(layout, 'type') === 'fixed';
  const ind = child(tblPr, 'tblInd');
  if (ind && (attr(ind, 'type') ?? 'dxa') === 'dxa') props.indent = twips(num(attr(ind, 'w')));
  const jc = val(child(tblPr, 'jc'));
  if (jc) props.align = jc === 'center' ? 'center' : jc === 'right' || jc === 'end' ? 'right' : 'left';
  const shd = child(tblPr, 'shd');
  if (shd) props.shading = shadingColor(shd);
  props.look = parseLook(child(tblPr, 'tblLook'));
  const spacing = child(tblPr, 'tblCellSpacing');
  if (spacing && (attr(spacing, 'type') ?? 'dxa') === 'dxa') props.cellSpacing = twips(num(attr(spacing, 'w')));
  const floating = child(tblPr, 'tblpPr');
  // Word takes one that says nothing for a table in the text.
  if (floating && floating.attributes.length > 0) {
    props.float = {
      x: (num(attr(floating, 'tblpX')) ?? 0) / 20,
      y: (num(attr(floating, 'tblpY')) ?? 0) / 20,
      xAlign: attr(floating, 'tblpXSpec') ?? undefined,
      yAlign: attr(floating, 'tblpYSpec') ?? undefined,
      apart: val(child(tblPr, 'tblOverlap')) === 'never',
      horzAnchor: attr(floating, 'horzAnchor') ?? 'text',
      vertAnchor: attr(floating, 'vertAnchor') ?? 'margin',
      distance: {
        top: (num(attr(floating, 'topFromText')) ?? 0) / 20,
        right: (num(attr(floating, 'rightFromText')) ?? 0) / 20,
        bottom: (num(attr(floating, 'bottomFromText')) ?? 0) / 20,
        left: (num(attr(floating, 'leftFromText')) ?? 0) / 20,
      },
    };
  }
  return props;
}

/** How much of a pattern is in its own colour, where the name does not say: stripes and lattices, drawn as an even tint. */
const PATTERNS: Record<string, number> = {
  solid: 1,
  horzStripe: 0.5,
  vertStripe: 0.5,
  diagStripe: 0.5,
  reverseDiagStripe: 0.5,
  horzCross: 0.75,
  diagCross: 0.75,
  thinHorzStripe: 0.25,
  thinVertStripe: 0.25,
  thinDiagStripe: 0.25,
  thinReverseDiagStripe: 0.25,
  thinHorzCross: 0.44,
  thinDiagCross: 0.44,
  pct12: 0.125,
  pct37: 0.375,
  pct62: 0.625,
  pct87: 0.875,
};

/** The colour of `w:shd`: its fill, with a pattern's own colour mixed in. */
export function shadingColor(element: Element | undefined): string | undefined {
  if (!element) return undefined;
  const pattern = val(element) ?? 'clear';
  if (pattern === 'nil') return undefined;
  const fill = color(attr(element, 'fill'));
  const share = PATTERNS[pattern] ?? (/^pct\d+$/.test(pattern) ? Number(pattern.slice(3)) / 100 : 0);
  if (share === 0) return fill;
  const [ground, ink] = [channels(fill ?? '#FFFFFF'), channels(color(attr(element, 'color')) ?? '#000000')];
  return `#${ground.map((value, index) => Math.ceil(value + (ink[index] - value) * share - 0.5).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
}

const channels = (hex: string) => [1, 3, 5].map((at) => parseInt(hex.slice(at, at + 2), 16));

/** What text of no colour of its own is set in: white on a dark ground, else black. Highlighting is no ground. */
export function automaticColor(ground: string | undefined): string {
  if (!ground) return '#000000';
  const [red, green, blue] = channels(ground);
  return 0.299 * red + 0.587 * green + 0.114 * blue < 60 ? '#FFFFFF' : '#000000';
}

/* ==========================================================================
   Theme
   ========================================================================== */

export interface Theme {
  majorFont: string;
  minorFont: string;
  colors: Record<string, string>;
  /** Line widths of the theme's line styles, points (index 1-based). */
  lineWidths: number[];
}

export function parseTheme(xml: string | null): Theme {
  const theme: Theme = { majorFont: 'Calibri Light', minorFont: 'Calibri', colors: {}, lineWidths: [0.75, 1, 1.5] };
  if (!xml) return theme;
  const document = parseXml(xml);
  const root = document.documentElement;

  const find = (node: Element, name: string): Element | undefined => {
    for (const next of Array.from(node.children)) {
      if (next.localName === name || next.nodeName.endsWith(`:${name}`)) return next;
      const deeper = find(next, name);
      if (deeper) return deeper;
    }
    return undefined;
  };

  const major = find(root, 'majorFont');
  const minor = find(root, 'minorFont');
  const latin = (node?: Element) => (node ? attr(child(node, 'latin'), 'typeface') : null);
  theme.majorFont = latin(major) || theme.majorFont;
  theme.minorFont = latin(minor) || theme.minorFont;

  const scheme = find(root, 'clrScheme');
  for (const entry of children(scheme)) {
    const name = entry.localName.replace(/^.*:/, '');
    const value = child(entry, 'srgbClr') ?? child(entry, 'sysClr');
    const hex = attr(value, 'val') === 'windowText' ? attr(value, 'lastClr') : attr(value, 'lastClr') ?? attr(value, 'val');
    if (hex && /^[0-9a-f]{6}$/i.test(hex)) theme.colors[name] = `#${hex.toUpperCase()}`;
  }
  // Word's aliases for the theme slots.
  theme.colors.tx1 = theme.colors.dk1 ?? '#000000';
  theme.colors.bg1 = theme.colors.lt1 ?? '#FFFFFF';
  theme.colors.tx2 = theme.colors.dk2 ?? '#44546A';
  theme.colors.bg2 = theme.colors.lt2 ?? '#E7E6E6';
  theme.colors.text1 = theme.colors.tx1;
  theme.colors.background1 = theme.colors.bg1;

  const lines = find(root, 'lnStyleLst');
  if (lines) theme.lineWidths = children(lines, 'ln').map((line) => (num(attr(line, 'w')) ?? 9525) / 12700);

  return theme;
}

/* ==========================================================================
   Styles
   ========================================================================== */

interface RawStyle {
  id: string;
  type: string;
  basedOn?: string;
  para?: ParaProps;
  run?: RunProps;
  table?: TableProps;
  cell?: CellFormat;
  parts?: TableStyle['parts'];
  rowBand?: number;
  colBand?: number;
}

/** Names of fonts for Chinese, Japanese, and Korean. */
const EAST_ASIAN = /[^\u0000-\u024f]|Mincho|Gothic|Meiryo|Sim(Sun|Hei)|Song|Kai|FangSong|MingLiU|YaHei|JhengHei|DengXian|Batang|Gulim|Dotum|Malgun|Noto (Sans|Serif) CJK/i;

export class StyleSheet {
  readonly defaultRun: RunProps;
  readonly defaultPara: ParaProps;
  readonly defaultParagraphStyle?: string;
  readonly defaultTableStyle?: string;
  private readonly styles = new Map<string, RawStyle>();
  private readonly paraCache = new Map<string, { para: ParaProps; run: RunProps }>();
  /** Whether the document's default East Asian font is an East Asian one. */
  readonly eastAsian: boolean = false;
  private readonly numbering: Numbering;

  constructor(xml: string | null, numbering: Numbering) {
    this.numbering = numbering;
    this.defaultRun = { font: undefined, fontTheme: 'minorHAnsi', size: 10 };
    this.defaultPara = {};
    if (!xml) return;

    const root = parseXml(xml).documentElement;
    const defaults = child(root, 'docDefaults');
    this.defaultRun = mergeRun(this.defaultRun, parseRunProps(path(defaults, 'rPrDefault', 'rPr')));
    this.defaultPara = parseParaProps(path(defaults, 'pPrDefault', 'pPr')) ?? {};
    const fonts = path(defaults, 'rPrDefault', 'rPr', 'rFonts');
    this.eastAsian = /EastAsia$/.test(attr(fonts, 'eastAsiaTheme') ?? '') || EAST_ASIAN.test(attr(fonts, 'eastAsia') ?? '');

    for (const node of children(root, 'style')) {
      const id = attr(node, 'styleId');
      if (!id) continue;
      const type = attr(node, 'type') ?? 'paragraph';
      const style: RawStyle = {
        id,
        type,
        basedOn: val(child(node, 'basedOn')) ?? undefined,
        para: parseParaProps(child(node, 'pPr')),
        run: parseRunProps(child(node, 'rPr')),
      };
      if (type === 'table') {
        const tblPr = child(node, 'tblPr');
        style.table = parseTableProps(tblPr);
        style.cell = parseCellFormat(child(node, 'tcPr'));
        // Word leaves borders out that a style gives all cells this way.
        if (style.cell) style.cell.borders = undefined;
        style.rowBand = num(val(child(tblPr, 'tblStyleRowBandSize')));
        style.colBand = num(val(child(tblPr, 'tblStyleColBandSize')));
        style.parts = {};
        for (const part of children(node, 'tblStylePr')) {
          const name = attr(part, 'type') as TablePartName;
          if (TABLE_PARTS.includes(name)) style.parts[name] = parseTablePart(part);
        }
      }
      this.styles.set(id, style);
      if (attr(node, 'default') === '1' || attr(node, 'default') === 'true') {
        if (type === 'paragraph') this.defaultParagraphStyle = id;
        if (type === 'table') this.defaultTableStyle = id;
      }
    }
  }

  private chain(id: string | undefined): RawStyle[] {
    const out: RawStyle[] = [];
    const seen = new Set<string>();
    let current = id ? this.styles.get(id) : undefined;
    while (current && !seen.has(current.id)) {
      seen.add(current.id);
      out.unshift(current);
      current = current.basedOn ? this.styles.get(current.basedOn) : undefined;
    }
    return out;
  }

  /** Paragraph style chain, merged: its paragraph props and the run props it gives its text. */
  paragraphStyle(id: string | undefined): { para: ParaProps; run: RunProps } {
    const key = id ?? this.defaultParagraphStyle ?? '';
    const cached = this.paraCache.get(key);
    if (cached) return cached;
    const chain = this.chain(key);
    const result = {
      para: chain.reduce<ParaProps>((para, style) => this.numbering.apply(para, style.para), {}),
      run: mergeRun(...chain.map((style) => style.run)),
    };
    this.paraCache.set(key, result);
    return result;
  }

  characterStyle(id: string | undefined): RunProps {
    if (!id) return {};
    return mergeRun(...this.chain(id).map((style) => style.run));
  }

  tableStyle(id: string | undefined): TableStyle {
    const chain = this.chain(id ?? this.defaultTableStyle);
    const parts: TableStyle['parts'] = {};
    for (const style of chain) {
      for (const [name, part] of Object.entries(style.parts ?? {}) as [TablePartName, TablePart][]) {
        const base = parts[name];
        parts[name] = { para: part.para ?? base?.para, run: part.run ?? base?.run, cell: part.cell ?? base?.cell, height: part.height ?? base?.height };
      }
    }
    return {
      cell: mergeCell(...chain.map((style) => style.cell)),
      parts,
      rowBand: chain.reduce((size, style) => style.rowBand ?? size, 0),
      colBand: chain.reduce((size, style) => style.colBand ?? size, 0),
      table: mergeTable(...chain.map((style) => style.table)),
      para: mergePara(...chain.map((style) => style.para)),
      run: mergeRun(...chain.map((style) => style.run)),
    };
  }

  /** The numbering a paragraph style carries (e.g. "3.1.1 Style" → numId 4). */
  styleNumbering(id: string | undefined): { numId?: string; ilvl?: number } {
    const para = this.paragraphStyle(id).para;
    return { numId: para.numId, ilvl: para.ilvl };
  }
}

/* ==========================================================================
   Numbering
   ========================================================================== */

export interface NumberingLevel {
  start: number;
  format: string;
  text: string;
  align: 'left' | 'center' | 'right';
  suffix: 'tab' | 'space' | 'nothing';
  para?: ParaProps;
  run?: RunProps;
  isLegal: boolean;
}

interface NumInstance {
  abstractId: string;
  overrides: Map<number, { start?: number; level?: NumberingLevel }>;
}

export class Numbering {
  private readonly abstracts = new Map<string, Map<number, NumberingLevel>>();
  private readonly instances = new Map<string, NumInstance>();
  /** Counters per abstract list, per level — lists sharing a definition continue. */
  private readonly counters = new Map<string, number[]>();
  private readonly startedInstances = new Set<string>();

  constructor(xml: string | null) {
    if (!xml) return;
    const root = parseXml(xml).documentElement;

    const parseLevel = (node: Element): NumberingLevel => ({
      start: num(val(child(node, 'start'))) ?? 1,
      format: val(child(node, 'numFmt')) ?? 'decimal',
      text: val(child(node, 'lvlText')) ?? '',
      align: ((val(child(node, 'lvlJc')) ?? 'left') as string).replace('start', 'left').replace('end', 'right') as NumberingLevel['align'],
      suffix: (val(child(node, 'suff')) ?? 'tab') as NumberingLevel['suffix'],
      para: parseParaProps(child(node, 'pPr')),
      run: parseRunProps(child(node, 'rPr')),
      isLegal: toggle(child(node, 'isLgl')) ?? false,
    });

    for (const node of children(root, 'abstractNum')) {
      const id = attr(node, 'abstractNumId');
      if (id === null) continue;
      const levels = new Map<number, NumberingLevel>();
      for (const level of children(node, 'lvl')) levels.set(num(attr(level, 'ilvl')) ?? 0, parseLevel(level));
      this.abstracts.set(id, levels);
    }

    for (const node of children(root, 'num')) {
      const id = attr(node, 'numId');
      const abstractId = val(child(node, 'abstractNumId'));
      if (id === null || abstractId === null) continue;
      const overrides = new Map<number, { start?: number; level?: NumberingLevel }>();
      for (const override of children(node, 'lvlOverride')) {
        const ilvl = num(attr(override, 'ilvl')) ?? 0;
        const level = child(override, 'lvl');
        overrides.set(ilvl, {
          start: num(val(child(override, 'startOverride'))),
          level: level ? parseLevel(level) : undefined,
        });
      }
      this.instances.set(id, { abstractId, overrides });
    }
  }

  level(numId: string | undefined, ilvl: number): NumberingLevel | undefined {
    if (!numId || numId === '0') return undefined;
    const instance = this.instances.get(numId);
    if (!instance) return undefined;
    return instance.overrides.get(ilvl)?.level ?? this.abstracts.get(instance.abstractId)?.get(ilvl);
  }

  /**
   * Adds a layer of paragraph properties. A layer that names a list (or another
   * level of it) brings in that level's indents: they replace what was set
   * before, and the layer's own indents replace them. Leaving a list (numId 0)
   * clears the indents. Measured in Word over some 100 combinations.
   */
  apply(base: ParaProps, layer: ParaProps | undefined): ParaProps {
    if (layer?.numId === undefined && layer?.ilvl === undefined) return mergePara(base, layer);
    const numId = layer.numId ?? base.numId;
    const list = numId === '0' ? { indLeft: 0, firstLine: 0 } : this.level(numId, layer.ilvl ?? base.ilvl ?? 0)?.para;
    return mergePara(base, list, layer);
  }

  /** Advances the list counter and returns the label text for this paragraph. */
  next(numId: string, ilvl: number): string | undefined {
    const instance = this.instances.get(numId);
    const level = this.level(numId, ilvl);
    if (!instance || !level) return undefined;

    const levels = this.abstracts.get(instance.abstractId) ?? new Map<number, NumberingLevel>();
    const key = instance.abstractId;
    const counters = this.counters.get(key) ?? [];

    // A list instance with a start override restarts its levels the first
    // time it is used; otherwise instances of one definition keep counting.
    if (!this.startedInstances.has(numId)) {
      this.startedInstances.add(numId);
      for (const [overrideLevel, override] of instance.overrides) {
        if (override.start !== undefined) counters[overrideLevel] = override.start - 1;
      }
    }

    const startOf = (index: number) => (index === ilvl ? level.start : (levels.get(index)?.start ?? 1));
    counters[ilvl] = (counters[ilvl] ?? startOf(ilvl) - 1) + 1;
    // A higher level resets everything below it.
    for (let deeper = ilvl + 1; deeper < 9; deeper++) counters[deeper] = undefined as unknown as number;
    this.counters.set(key, counters);

    return level.text.replace(/%(\d)/g, (_, digit: string) => {
      const index = Number(digit) - 1;
      const value = counters[index] ?? startOf(index);
      const format = level.isLegal && index !== ilvl ? 'decimal' : (index === ilvl ? level.format : levels.get(index)?.format ?? 'decimal');
      return formatNumber(value, format);
    });
  }
}

export function formatNumber(value: number, format: string): string {
  switch (format) {
    case 'lowerLetter':
      return letters(value).toLowerCase();
    case 'upperLetter':
      return letters(value);
    case 'lowerRoman':
      return roman(value).toLowerCase();
    case 'upperRoman':
      return roman(value);
    case 'decimalZero':
      return value < 10 ? `0${value}` : String(value);
    case 'bullet':
    case 'none':
      return '';
    default:
      return String(value);
  }
}

function letters(value: number): string {
  // Word repeats the letter: a, b, … z, aa, bb, …
  const index = (value - 1) % 26;
  const repeat = Math.floor((value - 1) / 26) + 1;
  return String.fromCharCode(65 + index).repeat(repeat);
}

function roman(value: number): string {
  const table: [number, string][] = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'],
    [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
  ];
  let out = '';
  let rest = value;
  for (const [amount, symbol] of table) {
    while (rest >= amount) {
      out += symbol;
      rest -= amount;
    }
  }
  return out;
}

/* ==========================================================================
   Settings
   ========================================================================== */

/** A box of a web page (`w:div`) and the room it keeps around its text, points. */
export interface WebBox {
  left: number;
  right: number;
  top: number;
  bottom: number;
}

/**
 * The web page boxes a document lists, by id: each with the boxes around it,
 * outermost first. Word keeps them for text that came from HTML, and lays them
 * out in print as well: Mendeley's bibliography gets its left indent from one.
 */
export function parseWebBoxes(xml: string | null): Map<string, WebBox[]> {
  const found = new Map<string, WebBox[]>();
  if (!xml) return found;
  const visit = (parent: Element | undefined, around: WebBox[]) => {
    for (const node of parent ? children(parent, 'div') : []) {
      const margin = (name: string) => (num(val(child(node, name))) ?? 0) / 20;
      const boxes = [...around, { left: margin('marLeft'), right: margin('marRight'), top: margin('marTop'), bottom: margin('marBottom') }];
      const id = attr(node, 'id');
      if (id !== null) found.set(id, boxes);
      for (const inner of children(node, 'divsChild')) visit(inner, boxes);
    }
  };
  visit(child(parseXml(xml).documentElement, 'divs'), []);
  return found;
}

export interface Settings {
  defaultTabStop: number;
  /** Even pages have headers and footers of their own. */
  evenAndOdd: boolean;
  /** The Word version whose layout the document keeps: 15 is Word 2013 and later. */
  compatibility: number;
  /** Spaces at the end of a line are underlined too. */
  underlineTrailing: boolean;
}

export function parseSettings(xml: string | null): Settings {
  const settings: Settings = { defaultTabStop: 36, evenAndOdd: false, compatibility: 12, underlineTrailing: false };
  if (!xml) return settings;
  const root = parseXml(xml).documentElement;
  const tab = num(val(child(root, 'defaultTabStop')));
  if (tab) settings.defaultTabStop = tab / 20;
  for (const node of children(child(root, 'compat') ?? root, 'compatSetting')) {
    if (attr(node, 'name') === 'compatibilityMode') settings.compatibility = num(val(node)) ?? settings.compatibility;
  }
  settings.underlineTrailing = toggle(child(child(root, 'compat'), 'ulTrailSpace')) ?? false;
  settings.evenAndOdd = toggle(child(root, 'evenAndOddHeaders')) ?? false;
  return settings;
}
