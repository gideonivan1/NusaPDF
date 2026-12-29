/**
 * Reads a .docx into a layout-ready model: blocks of paragraphs and tables
 * whose formatting is already resolved through the style hierarchy, grouped
 * into sections, plus every picture, shape, and text box with its position.
 *
 * What is deliberately *not* done here is decide where anything lands on a
 * page — that belongs to layout.ts, which needs font metrics.
 */

import { strFromU8, unzipSync } from 'fflate';
import {
  mergeCell,
  mergePara,
  mergeRun,
  mergeTable,
  Numbering,
  parseCellFormat,
  parseLook,
  parseParaProps,
  parseRunProps,
  parseSettings,
  parseTableProps,
  parseTableWidth,
  parseTheme,
  parseWebBoxes,
  StyleSheet,
  type CellMargins,
  type ParaProps,
  type RunProps,
  type Settings,
  type TableBorders,
  type TableProps,
  type TableWidth,
  type Theme,
  type WebBox,
} from './styles';
import { DASHES, type Geometry, type LineEnd, onItsSide, readGeometry, readLineEnd, stretched, type TextTurn, textTurn, turnTo, withinGroup } from '../geometry';
import { bookmarkKey, type Link, linkOfField, linkTo } from './links';
import { readMath, type MathAlign, type MathNode } from './math';
import { styleCell } from './table-style';
import { attr, child, children, descendants, emu, localName, num, parseXml, path, toggle, val } from './xml';

/* ==========================================================================
   Model
   ========================================================================== */

export interface Crop {
  /** Fractions (0–1) cut from each side. */
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export type Inline =
  | { kind: 'text'; text: string; props: RunProps }
  | { kind: 'tab'; props: RunProps; ptab?: { align: 'left' | 'center' | 'right'; relativeTo: 'margin' | 'indent' } }
  | { kind: 'break'; type: 'line' | 'page' | 'column'; props: RunProps }
  | { kind: 'field'; field: 'PAGE' | 'NUMPAGES'; props: RunProps }
  | { kind: 'drawing'; link?: Link; width: number; height: number; shapes: Shape[]; around: Sides; props: RunProps }
  | {
      kind: 'math';
      nodes: MathNode[];
      align: MathAlign;
      /** Alone on its line: set large, and by its own alignment. */
      display: boolean;
      props: RunProps;
    }
  | { kind: 'anchor'; anchor: Anchor };

export interface ListLabel {
  text: string;
  props: RunProps;
  suffix: 'tab' | 'space' | 'nothing';
  align: 'left' | 'center' | 'right';
}

/** Room on each side of something, points. */
export interface Sides {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

/** Room a drawing's effects take around it: a shadow, a bevel. */
function effectSides(frame: Element | undefined): Sides {
  const effect = child(frame, 'effectExtent');
  const side = (name: string) => emu(num(attr(effect, name))) ?? 0;
  return { top: side('t'), bottom: side('b'), left: side('l'), right: side('r') };
}

export interface Paragraph {
  kind: 'paragraph';
  props: ParaProps;
  /** Formatting of the paragraph mark — sets the height of an empty line. */
  mark: RunProps;
  inlines: Inline[];
  label?: ListLabel;
  /** Bookmarks in it, where it has no text for them to be at. */
  bookmarks?: string[];
  /** Web page boxes it stands in, outermost first. */
  boxes?: WebBox[];
}

/** Text directions that turn a cell's text, by their names in both editions of the standard. */
const CELL_TURNS: Record<string, 90 | 270 | undefined> = { btLr: 270, lr: 270, tbRl: 90, rl: 90, tbRlV: 90, rlV: 90, tbLrV: 90, lrV: 90 };

export interface Cell {
  span: number;
  width?: TableWidth;
  noWrap?: boolean;
  vMerge?: 'restart' | 'continue';
  borders?: TableBorders;
  shading?: string;
  vAlign: 'top' | 'center' | 'bottom';
  /** Text that runs down the cell (90) or up (270). */
  turn?: 90 | 270;
  margins?: CellMargins;
  blocks: Block[];
}

export interface Row {
  height?: number;
  heightRule: 'auto' | 'atLeast' | 'exact';
  header: boolean;
  cantSplit: boolean;
  gridBefore: number;
  /** What the columns left out before and after the cells ask for. */
  before?: TableWidth;
  after?: TableWidth;
  gridAfter: number;
  cells: Cell[];
}

export interface Table {
  kind: 'table';
  props: TableProps;
  /** Column widths, points. */
  grid: number[];
  rows: Row[];
  boxes?: WebBox[];
}

export type Block = Paragraph | Table;

export type ShapeFill = { color: string; opacity: number } | null;

export interface ShapeBox {
  kind: 'box';
  x: number;
  y: number;
  w: number;
  h: number;
  geometry: Geometry;
  fill: ShapeFill;
  stroke: { color: string; width: number; opacity: number; dash?: number[]; head?: LineEnd; tail?: LineEnd } | null;
  rotation: number;
  flipH: boolean;
  flipV: boolean;
  text?: {
    blocks: Block[];
    insets: { left: number; top: number; right: number; bottom: number };
    anchor: 'top' | 'center' | 'bottom';
    /** The box is made to fit its text. */
    grows: boolean;
    turn: TextTurn;
  };
}

export interface ShapePicture {
  kind: 'picture';
  x: number;
  y: number;
  w: number;
  h: number;
  image: string;
  crop?: Crop;
  rotation: number;
  flipH: boolean;
  flipV: boolean;
}

export type Shape = ShapeBox | ShapePicture;

export interface AnchorPosition {
  from: string;
  offset?: number;
  align?: string;
}

export interface Anchor {
  behind: boolean;
  z: number;
  h: AnchorPosition;
  v: AnchorPosition;
  width: number;
  height: number;
  wrap: 'none' | 'square' | 'tight' | 'through' | 'topAndBottom';
  /** Which sides of the object text may flow along. */
  wrapSide: 'bothSides' | 'left' | 'right' | 'largest';
  /** Distances text keeps from the object, points. */
  distance: { top: number; bottom: number; left: number; right: number };
  link?: Link;
  /**
   * How far the area text avoids reaches past the object's box on each side,
   * points: the wrap polygon for tight and through wrapping, the effect
   * extent (shadows, glow) otherwise.
   */
  outset: Sides;
  /** Room its effects take, which counts where it is aligned to something. */
  effect: Sides;
  /** Tight and through wrapping: the outline text follows, points from the object's top left. */
  polygon?: { x: number; y: number }[];
  shapes: Shape[];
}

export interface Section {
  width: number;
  height: number;
  margins: { top: number; bottom: number; left: number; right: number; header: number; footer: number };
  /** Set as "exactly" (a negative margin): a tall header or footer runs into the text. */
  exactTop: boolean;
  exactBottom: boolean;
  headers: Partial<Record<'default' | 'first' | 'even', Block[]>>;
  footers: Partial<Record<'default' | 'first' | 'even', Block[]>>;
  titlePage: boolean;
  type: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' | 'nextColumn';
  pageNumberStart?: number;
  pageNumberFormat?: string;
  blocks: Block[];
}

export interface DocxImage {
  data: Uint8Array;
  type: 'png' | 'jpg' | 'other';
  mime: string;
}

export interface DocxDocument {
  sections: Section[];
  images: Map<string, DocxImage>;
  theme: Theme;
  settings: Settings;
  styles: StyleSheet;
}

/* ==========================================================================
   Package
   ========================================================================== */

type Files = Record<string, Uint8Array>;

function text(files: Files, name: string): string | null {
  const entry = files[name];
  return entry ? strFromU8(entry) : null;
}

function readRels(files: Files, part: string): Map<string, string> {
  const slash = part.lastIndexOf('/');
  const dir = part.slice(0, slash + 1);
  const relsPath = `${dir}_rels/${part.slice(slash + 1)}.rels`;
  const xml = text(files, relsPath);
  const map = new Map<string, string>();
  if (!xml) return map;
  for (const node of children(parseXml(xml).documentElement, 'Relationship')) {
    const id = attr(node, 'Id');
    const target = attr(node, 'Target');
    if (!id || !target || attr(node, 'TargetMode') === 'External') continue;
    map.set(id, resolvePath(dir, target));
  }
  return map;
}

/** The addresses a part links to, which its other relationships leave out. */
function readLinks(files: Files, part: string): Map<string, string> {
  const slash = part.lastIndexOf('/');
  const xml = text(files, `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`);
  const map = new Map<string, string>();
  if (!xml) return map;
  for (const node of children(parseXml(xml).documentElement, 'Relationship')) {
    const [id, target] = [attr(node, 'Id'), attr(node, 'Target')];
    if (id && target && attr(node, 'Type')?.endsWith('/hyperlink')) map.set(id, target);
  }
  return map;
}

function resolvePath(dir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (dir + target).split('/');
  const out: string[] = [];
  for (const part of parts) {
    if (part === '..') out.pop();
    else if (part !== '.' && part !== '') out.push(part);
  }
  return out.join('/');
}

/* ==========================================================================
   Parser
   ========================================================================== */

interface FieldState {
  instruction: string;
  phase: 'code' | 'result';
  /** A dynamic field (PAGE) replaces its cached result. */
  replaced: boolean;
  /** Which dynamic field, once known. */
  code?: 'PAGE' | 'NUMPAGES';
  emitted?: boolean;
  /** Where it leads, once asked for. */
  link?: Link | null;
}

interface Context {
  rels: Map<string, string>;
  /** Addresses of links, by relationship. */
  links: Map<string, string>;
  /** Formatting a table style lends to the paragraphs inside it. */
  tablePara?: ParaProps;
  tableRun?: RunProps;
}

class Parser {
  readonly styles: StyleSheet;
  readonly numbering: Numbering;
  readonly theme: Theme;
  readonly settings: Settings;
  readonly images = new Map<string, DocxImage>();
  private fields: FieldState[] = [];
  /** The hyperlink being read. */
  private link?: Link;
  /** Bookmarks read whose place in the text is still to come, and how many inlines of the paragraph come before each. */
  private bookmarks: { name: string; at: number }[] = [];
  private webBoxes?: Map<string, WebBox[]>;

  private readonly files: Files;

  constructor(files: Files) {
    this.files = files;
    this.numbering = new Numbering(text(files, 'word/numbering.xml'));
    this.styles = new StyleSheet(text(files, 'word/styles.xml'), this.numbering);
    this.theme = parseTheme(text(files, 'word/theme/theme1.xml'));
    this.settings = parseSettings(text(files, 'word/settings.xml'));
  }

  document(): DocxDocument {
    const xml = text(this.files, 'word/document.xml');
    if (!xml) throw new Error('Bukan berkas Word (.docx) yang valid');
    const root = parseXml(xml).documentElement;
    const body = child(root, 'body');
    const context: Context = { rels: readRels(this.files, 'word/document.xml'), links: readLinks(this.files, 'word/document.xml') };

    const sections: Section[] = [];
    let current: Block[] = [];

    const visit = (element: Element) => {
      for (const node of children(element)) {
        const name = localName(node);
        if (name === 'p') {
          const paragraph = this.paragraph(node, context);
          // A paragraph carrying sectPr closes the section it belongs to. Left
          // empty it is only a mark: it takes no room, and never a page of its
          // own — measured, even right after a page break or on a full page.
          const sectPr = path(node, 'pPr', 'sectPr');
          const mark = sectPr !== undefined && paragraph?.inlines.length === 0 && !paragraph.label && current.length > 0;
          if (paragraph && !mark) current.push(paragraph);
          if (sectPr) {
            sections.push(this.section(sectPr, current, context));
            current = [];
          }
        } else if (name === 'tbl') {
          current.push(this.table(node, context));
        } else if (name === 'sdt') {
          visit(child(node, 'sdtContent') ?? node);
        } else if (name === 'customXml' || name === 'smartTag') {
          visit(node);
        } else if (name === 'AlternateContent') {
          const choice = child(node, 'Choice');
          if (choice) visit(choice);
        } else if (name === 'sectPr') {
          sections.push(this.section(node, current, context));
          current = [];
        }
      }
    };

    if (body) visit(body);
    if (current.length > 0) {
      if (sections.length > 0) sections[sections.length - 1].blocks.push(...current);
      else sections.push(this.section(undefined, current, context));
    }
    for (const section of sections) section.blocks = joinHiddenMarks(section.blocks);
    this.story(spaceBoxes(sections.flatMap((section) => section.blocks)));
    // A header or footer a section does not name is the previous section's,
    // each kind (default, first, even) on its own.
    for (let index = 1; index < sections.length; index++) {
      sections[index].headers = { ...sections[index - 1].headers, ...sections[index].headers };
      sections[index].footers = { ...sections[index - 1].footers, ...sections[index].footers };
    }

    return { sections, images: this.images, theme: this.theme, settings: this.settings, styles: this.styles };
  }

  /* -------------------------------------------------------- sections */

  private section(sectPr: Element | undefined, blocks: Block[], context: Context): Section {
    const size = child(sectPr, 'pgSz');
    const margins = child(sectPr, 'pgMar');
    const twip = (element: Element | undefined, name: string, fallback: number) =>
      (num(attr(element, name)) ?? fallback * 20) / 20;

    const width = twip(size, 'w', 595.3);
    const height = twip(size, 'h', 841.9);
    const landscape = attr(size, 'orient') === 'landscape' && width < height;

    const section: Section = {
      width: landscape ? height : width,
      height: landscape ? width : height,
      margins: {
        top: Math.abs(twip(margins, 'top', 72)),
        bottom: Math.abs(twip(margins, 'bottom', 72)),
        left: twip(margins, 'left', 72),
        right: twip(margins, 'right', 72),
        header: twip(margins, 'header', 35.4),
        footer: twip(margins, 'footer', 35.4),
      },
      exactTop: twip(margins, 'top', 72) < 0,
      exactBottom: twip(margins, 'bottom', 72) < 0,
      headers: {},
      footers: {},
      titlePage: toggle(child(sectPr, 'titlePg')) ?? false,
      type: ((val(child(sectPr, 'type')) ?? 'nextPage') as Section['type']),
      blocks,
    };

    const pageNumbers = child(sectPr, 'pgNumType');
    if (pageNumbers) {
      section.pageNumberStart = num(attr(pageNumbers, 'start'));
      section.pageNumberFormat = attr(pageNumbers, 'fmt') ?? undefined;
    }

    for (const [kind, target] of [
      ['headerReference', section.headers],
      ['footerReference', section.footers],
    ] as const) {
      for (const reference of children(sectPr, kind)) {
        const type = (attr(reference, 'type') ?? 'default') as 'default' | 'first' | 'even';
        const id = attr(reference, 'r:id') ?? attr(reference, 'id');
        const part = id ? context.rels.get(id) : undefined;
        if (!part) continue;
        const xml = text(this.files, part);
        if (!xml) continue;
        const partContext: Context = { rels: readRels(this.files, part), links: readLinks(this.files, part) };
        const saved = this.fields;
        this.fields = [];
        target[type] = this.story(this.blocks(parseXml(xml).documentElement, partContext));
        this.fields = saved;
      }
    }

    return section;
  }

  /** Block content of a container (a header, a cell, a text box). */
  blocks(container: Element, context: Context): Block[] {
    const out: Block[] = [];
    const visit = (element: Element) => {
      for (const node of children(element)) {
        const name = localName(node);
        if (name === 'p') {
          const paragraph = this.paragraph(node, context);
          if (paragraph) out.push(paragraph);
        } else if (name === 'tbl') {
          out.push(this.table(node, context));
        } else if (name === 'sdt') {
          visit(child(node, 'sdtContent') ?? node);
        } else if (name === 'customXml' || name === 'smartTag') {
          visit(node);
        } else if (name === 'AlternateContent') {
          const choice = child(node, 'Choice');
          if (choice) visit(choice);
        }
      }
    };
    visit(container);
    return spaceBoxes(joinHiddenMarks(out));
  }

  /**
   * Contextual spacing: a paragraph drops the space towards a neighbour of the
   * same style. Neighbours are the paragraphs next to it in the text, from cell
   * to cell and in and out of tables, where each row ends in a mark of its own
   * in the default style. Measured in Word.
   */
  private story(blocks: Block[]): Block[] {
    const text: { styleId?: string; props?: ParaProps }[] = [];
    const visit = (list: Block[]) => {
      for (const block of list) {
        if (block.kind === 'paragraph') text.push({ styleId: block.props.styleId, props: block.props });
        else {
          for (const row of block.rows) {
            for (const cell of row.cells) visit(cell.blocks);
            text.push({ styleId: this.styles.defaultParagraphStyle });
          }
        }
      }
    };
    visit(blocks);
    text.forEach(({ styleId, props }, index) => {
      if (!props?.contextual) return;
      if (index > 0 && text[index - 1].styleId === styleId) Object.assign(props, { before: 0, beforeAuto: false });
      if (index < text.length - 1 && text[index + 1].styleId === styleId) Object.assign(props, { after: 0, afterAuto: false });
    });
    return blocks;
  }

  /* ------------------------------------------------------ paragraphs */

  /** The web page boxes named by a `divId`. The list can be long, so it is read when first needed. */
  private boxes(properties: Element | undefined): WebBox[] | undefined {
    const id = val(child(properties, 'divId'));
    if (id === null) return undefined;
    if (!this.webBoxes) {
      try {
        this.webBoxes = parseWebBoxes(text(this.files, 'word/webSettings.xml'));
      } catch {
        // Only margins are lost with it: a damaged list is no reason to give up on the document.
        this.webBoxes = new Map();
      }
    }
    return this.webBoxes.get(id);
  }

  /** Bookmarks may also start before a paragraph, a table or one of its rows or cells. */
  private bookmarksBefore(node: Element) {
    for (let before = node.previousSibling; before; before = before.previousSibling) {
      if (before.nodeType !== 1) continue;
      const name = localName(before as Element);
      if (name === 'bookmarkStart') this.bookmark(before as Element, 0);
      else if (name !== 'bookmarkEnd' && name !== 'proofErr') return;
    }
    // The first thing in a content control, such as a table of contents.
    const parent = node.parentNode as Element | null;
    if (parent && localName(parent) === 'sdtContent' && parent.parentNode) this.bookmarksBefore(parent.parentNode as Element);
  }

  private bookmark(node: Element, at: number) {
    const name = attr(node, 'name');
    if (name) this.bookmarks.push({ name: bookmarkKey(name), at });
  }

  /** Reads the text of a box amid a paragraph, whose own link and bookmarks are not the box's. */
  private within<T>(read: () => T): T {
    const { link, bookmarks } = this;
    this.link = undefined;
    this.bookmarks = [];
    const result = read();
    this.link = link;
    this.bookmarks = bookmarks;
    return result;
  }

  /** Ties the bookmarks read to the text after them, or before them where the paragraph ends. */
  private placeBookmarks(inlines: Inline[]): string[] | undefined {
    const rest: string[] = [];
    for (const { name, at } of this.bookmarks) {
      const holds = (inline: Inline) => inline.kind === 'text' || inline.kind === 'tab' || inline.kind === 'field';
      const after = inlines.findIndex((inline, index) => index >= at && holds(inline));
      const index = after >= 0 ? after : inlines.findLastIndex(holds);
      const inline = inlines[index];
      if (!inline || inline.kind === 'anchor') rest.push(name);
      else inlines[index] = { ...inline, props: { ...inline.props, bookmarks: [...(inline.props.bookmarks ?? []), name] } } as Inline;
    }
    this.bookmarks = [];
    return rest.length > 0 ? rest : undefined;
  }

  private paragraph(node: Element, context: Context): Paragraph | null {
    this.bookmarksBefore(node);
    const direct = parseParaProps(child(node, 'pPr'));
    const styleId = direct?.styleId ?? this.styles.defaultParagraphStyle;
    const style = this.styles.paragraphStyle(styleId);

    // Numbering can come from the paragraph or from its style.
    const numId = direct?.numId ?? style.para.numId;
    const ilvl = direct?.ilvl ?? style.para.ilvl ?? 0;
    const level = this.numbering.level(numId, ilvl);

    const props = this.numbering.apply(mergePara(this.styles.defaultPara, context.tablePara, style.para), direct);
    props.styleId = styleId;
    const boxes = this.boxes(child(node, 'pPr'));
    for (const box of boxes ?? []) {
      props.indLeft = (props.indLeft ?? 0) + box.left;
      props.indRight = (props.indRight ?? 0) + box.right;
    }

    const baseRun = mergeRun(this.styles.defaultRun, context.tableRun, style.run);
    const mark = mergeRun(baseRun, parseRunProps(path(node, 'pPr', 'rPr')));

    const inlines: Inline[] = [];
    this.runsOf(node, context, baseRun, inlines);
    const bookmarks = this.placeBookmarks(inlines);
    displayMath(inlines);

    let label: ListLabel | undefined;
    if (level && numId) {
      const labelText = this.numbering.next(numId, ilvl);
      if (labelText !== undefined && (labelText !== '' || level.format === 'bullet')) {
        label = {
          text: labelText,
          // The label takes the paragraph mark's formatting, but not its
          // underline or shading, then the level's own.
          props: mergeRun({ ...mark, underline: undefined, shading: undefined }, level.run),
          suffix: level.suffix,
          align: level.align,
        };
      }
    }

    return { kind: 'paragraph', props, mark, inlines, label, boxes, bookmarks };
  }

  private runsOf(element: Element, context: Context, base: RunProps, out: Inline[]): void {
    for (const node of children(element)) {
      const name = localName(node);
      switch (name) {
        case 'r':
          this.run(node, context, base, out);
          break;
        case 'hyperlink': {
          const outer = this.link;
          const id = attr(node, 'r:id') ?? attr(node, 'id');
          this.link = linkTo(id ? context.links.get(id) : undefined, attr(node, 'anchor') ?? undefined) ?? outer;
          this.runsOf(node, context, base, out);
          this.link = outer;
          break;
        }
        case 'bookmarkStart':
          this.bookmark(node, out.length);
          break;
        case 'smartTag':
        case 'customXml':
        case 'ins':
        case 'moveTo':
        case 'dir':
        case 'bdo':
          this.runsOf(node, context, base, out);
          break;
        case 'sdt':
          this.runsOf(child(node, 'sdtContent') ?? node, context, base, out);
          break;
        case 'oMath':
        case 'oMathPara':
          this.math(node, base, out);
          break;
        case 'fldSimple': {
          const instruction = (attr(node, 'instr') ?? '').trim().split(/\s+/)[0]?.toUpperCase();
          if (instruction === 'PAGE' || instruction === 'NUMPAGES') {
            const props = mergeRun(base, parseRunProps(path(node, 'r', 'rPr')));
            out.push({ kind: 'field', field: instruction, props });
          } else {
            const outer = this.link;
            this.link = outer ?? linkOfField(attr(node, 'instr') ?? '');
            this.runsOf(node, context, base, out);
            this.link = outer;
          }
          break;
        }
        case 'AlternateContent': {
          const choice = child(node, 'Choice');
          if (choice) this.runsOf(choice, context, base, out);
          break;
        }
        default:
          break;
      }
    }
  }

  private math(node: Element, base: RunProps, out: Inline[]): void {
    if (this.hiddenByField()) return;
    const resolve = (rPr: Element | undefined): RunProps => {
      const direct = parseRunProps(rPr);
      return mergeRun(base, this.styles.characterStyle(direct?.styleId), direct);
    };
    const nodes = readMath(node, resolve);
    if (nodes.length === 0) return;
    const align = val(path(node, 'oMathParaPr', 'jc'));
    out.push({
      kind: 'math',
      nodes,
      align: align === 'left' || align === 'right' || align === 'center' ? align : 'centerGroup',
      display: false,
      props: resolve(descendants(node, 'rPr').find((rPr) => child(rPr, 'sz'))),
    });
  }

  private hiddenByField(): boolean {
    return this.fields.some((field) => field.phase === 'code' || field.replaced);
  }

  /** The link text read now is part of: a hyperlink's, or that of the innermost field that makes one. */
  private linkHere(): Link | undefined {
    if (this.link) return this.link;
    for (const field of [...this.fields].reverse()) {
      if (field.phase !== 'result') continue;
      field.link ??= linkOfField(field.instruction) ?? null;
      if (field.link) return field.link;
    }
    return undefined;
  }

  private run(node: Element, context: Context, base: RunProps, out: Inline[]): void {
    const direct = parseRunProps(child(node, 'rPr'));
    // Word shows table-of-contents entries without the Hyperlink character
    // style they carry: black, not underlined.
    const inToc = this.fields.some((field) => /^\s*TOC\b/i.test(field.instruction));
    const characterStyle = inToc && direct?.styleId === 'Hyperlink' ? {} : this.styles.characterStyle(direct?.styleId);
    const plain = mergeRun(base, characterStyle, direct);

    for (const item of children(node)) {
      const name = localName(item);
      const link = name === 'fldChar' || name === 'instrText' ? undefined : this.linkHere();
      const props = link ? { ...plain, link } : plain;

      if (name === 'fldChar') {
        const type = attr(item, 'fldCharType');
        if (type === 'begin') this.fields.push({ instruction: '', phase: 'code', replaced: false });
        else if (type === 'separate') {
          const field = this.fields[this.fields.length - 1];
          if (field) {
            field.phase = 'result';
            const code = field.instruction.trim().split(/\s+/)[0]?.toUpperCase();
            if ((code === 'PAGE' || code === 'NUMPAGES') && !this.hiddenByField()) {
              // Emitted at the first cached result character, so the number
              // takes the result's formatting, as Word shows it.
              field.replaced = true;
              field.code = code;
            }
          }
        } else if (type === 'end') {
          const field = this.fields.pop();
          if (field?.replaced && field.code && !field.emitted && !this.hiddenByField()) {
            out.push({ kind: 'field', field: field.code, props });
          }
          if (field && field.phase === 'code') {
            // A field with no cached result still shows its value.
            const code = field.instruction.trim().split(/\s+/)[0]?.toUpperCase();
            if ((code === 'PAGE' || code === 'NUMPAGES') && !this.hiddenByField()) {
              out.push({ kind: 'field', field: code, props });
            }
          }
        }
        continue;
      }

      if (name === 'instrText') {
        const field = this.fields[this.fields.length - 1];
        if (field && field.phase === 'code') field.instruction += item.textContent ?? '';
        continue;
      }

      const open = this.fields[this.fields.length - 1];
      if (open?.replaced && open.code && !open.emitted && open.phase === 'result' && name === 't') {
        open.emitted = true;
        if (this.fields.every((field) => field === open || (field.phase === 'result' && !field.replaced))) {
          out.push({ kind: 'field', field: open.code, props });
        }
        continue;
      }
      if (this.hiddenByField()) continue;
      if (props.vanish && name !== 'drawing') continue;

      switch (name) {
        case 't':
          // Typed as a character, Word draws a soft hyphen always, and never breaks at it.
          if (item.textContent) out.push({ kind: 'text', text: item.textContent.replace(/\u00ad/g, '\u2011'), props });
          break;
        case 'tab':
          out.push({ kind: 'tab', props });
          break;
        case 'ptab': {
          // A positional tab: aligned to the margin or indent, not to stops.
          const alignment = attr(item, 'alignment');
          out.push({
            kind: 'tab',
            props,
            ptab: {
              align: alignment === 'right' ? 'right' : alignment === 'center' ? 'center' : 'left',
              relativeTo: attr(item, 'relativeTo') === 'indent' ? 'indent' : 'margin',
            },
          });
          break;
        }
        case 'br': {
          const type = attr(item, 'type');
          out.push({ kind: 'break', type: type === 'page' ? 'page' : type === 'column' ? 'column' : 'line', props });
          break;
        }
        case 'cr':
          out.push({ kind: 'break', type: 'line', props });
          break;
        case 'noBreakHyphen':
          out.push({ kind: 'text', text: '\u2011', props });
          break;
        case 'softHyphen':
          out.push({ kind: 'text', text: '\u00ad', props });
          break;
        case 'sym': {
          const code = parseInt(attr(item, 'char') ?? '', 16);
          if (Number.isFinite(code)) {
            out.push({
              kind: 'text',
              text: String.fromCodePoint(code < 0xf000 && code < 0x100 ? code + 0xf000 : code),
              props: { ...props, font: attr(item, 'font') ?? props.font, fontTheme: undefined },
            });
          }
          break;
        }
        case 'drawing':
          this.drawing(item, context, props, out);
          break;
        case 'AlternateContent': {
          const choice = child(item, 'Choice');
          const drawing = choice ? child(choice, 'drawing') : undefined;
          if (drawing) this.drawing(drawing, context, props, out);
          break;
        }
        default:
          break;
      }
    }
  }

  /* ---------------------------------------------------------- tables */

  private table(node: Element, context: Context): Table {
    const direct = parseTableProps(child(node, 'tblPr'));
    const style = this.styles.tableStyle(direct?.styleId);
    const props = mergeTable(style.table, direct);
    // Word's built-in cell margins come with its default table style. Measured:
    // in a document that has none, text all but touches the cell's edge.
    const side = this.styles.defaultTableStyle ? 5.4 : 0.5;
    props.cellMargins = { left: side, right: side, top: 0, bottom: 0, ...props.cellMargins };

    const grid = children(child(node, 'tblGrid'), 'gridCol').map((col) => (num(attr(col, 'w')) ?? 0) / 20);
    const rows: Row[] = [];
    const rowNodes: Element[] = [];
    const collectRows = (element: Element) => {
      for (const next of children(element)) {
        const name = localName(next);
        if (name === 'tr') rowNodes.push(next);
        else if (name === 'sdt') collectRows(child(next, 'sdtContent') ?? next);
        else if (name === 'customXml') collectRows(next);
      }
    };
    collectRows(node);
    const isHeader = (rowNode: Element | undefined) => toggle(path(rowNode, 'trPr', 'tblHeader')) ?? false;
    const body = rowNodes.findIndex((rowNode) => !isHeader(rowNode));
    const headers = body < 0 ? rowNodes.length : Math.max(1, body);

    this.bookmarksBefore(node);
    rowNodes.forEach((rowNode, rowIndex) => {
      this.bookmarksBefore(rowNode);
      const trPr = child(rowNode, 'trPr');
      const heightNode = child(trPr, 'trHeight');
      const row: Row = {
        height: heightNode ? (num(val(heightNode)) ?? 0) / 20 : undefined,
        heightRule: ((attr(heightNode, 'hRule') ?? 'atLeast') as Row['heightRule']),
        header: isHeader(rowNode),
        cantSplit: toggle(child(trPr, 'cantSplit')) ?? false,
        gridBefore: num(val(child(trPr, 'gridBefore'))) ?? 0,
        before: parseTableWidth(child(trPr, 'wBefore')),
        after: parseTableWidth(child(trPr, 'wAfter')),
        gridAfter: num(val(child(trPr, 'gridAfter'))) ?? 0,
        cells: [],
      };

      const cellNodes: Element[] = [];
      const collectCells = (element: Element) => {
        for (const next of children(element)) {
          const name = localName(next);
          if (name === 'tc') cellNodes.push(next);
          else if (name === 'sdt') collectCells(child(next, 'sdtContent') ?? next);
          else if (name === 'customXml') collectCells(next);
        }
      };
      collectCells(rowNode);

      cellNodes.forEach((cellNode, index) => {
        const place = { row: rowIndex, rows: rowNodes.length, cell: index, cells: cellNodes.length, headers };
        const styled = styleCell(style, props.look ?? parseLook(undefined), place);
        const cellContext: Context = {
          rels: context.rels,
          links: context.links,
          // Of a table around this one, Word passes nothing on.
          tablePara: styled.para,
          tableRun: styled.run,
        };
        const tcPr = child(cellNode, 'tcPr');
        const vMerge = child(tcPr, 'vMerge');
        const format = mergeCell(styled.cell, parseCellFormat(tcPr));
        this.bookmarksBefore(cellNode);
        const blocks = this.blocks(cellNode, cellContext);
        // "Hide end of cell mark": an empty last paragraph, which is only
        // there because a cell ends in one, takes no room.
        const end = blocks[blocks.length - 1];
        if (toggle(child(tcPr, 'hideMark')) && end?.kind === 'paragraph' && end.inlines.length === 0 && !end.label && !end.boxes) blocks.pop();
        row.cells.push({
          span: num(val(child(tcPr, 'gridSpan'))) ?? 1,
          width: parseTableWidth(child(tcPr, 'tcW')),
          noWrap: toggle(child(tcPr, 'noWrap')),
          vMerge: vMerge ? (val(vMerge) === 'restart' ? 'restart' : 'continue') : undefined,
          borders: format.borders,
          shading: format.shading ?? undefined,
          vAlign: format.vAlign ?? 'top',
          // Measured: a table style's text direction does nothing.
          turn: CELL_TURNS[val(child(tcPr, 'textDirection')) ?? ''],
          margins: format.margins,
          blocks,
        });
        row.height ??= styled.height;
      });

      rows.push(row);
    });

    // The cells decide how many columns there are, not the grid.
    const columns = Math.max(0, ...rows.map((row) => row.gridBefore + row.gridAfter + row.cells.reduce((sum, cell) => sum + Math.max(1, cell.span), 0)));
    while (grid.length < columns) grid.push(0);
    grid.length = columns;

    // Boxes do not move a table: measured, it stays at the margin.
    return { kind: 'table', props, grid, rows, boxes: this.boxes(path(node, 'tr', 'trPr')) };
  }

  /* -------------------------------------------------------- drawings */

  private image(rels: Map<string, string>, id: string | null): string | undefined {
    if (!id) return undefined;
    const target = rels.get(id);
    if (!target) return undefined;
    if (!this.images.has(target)) {
      const data = this.files[target];
      if (!data) return undefined;
      const lower = target.toLowerCase();
      const type = lower.endsWith('.png') ? 'png' : /\.jpe?g$/.test(lower) ? 'jpg' : 'other';
      const mime =
        type === 'png' ? 'image/png' : type === 'jpg' ? 'image/jpeg' : lower.endsWith('.gif') ? 'image/gif' : lower.endsWith('.bmp') ? 'image/bmp' : 'application/octet-stream';
      this.images.set(target, { data, type, mime });
    }
    return target;
  }

  private crop(blipFill: Element | undefined): Crop | undefined {
    const rect = child(blipFill, 'srcRect');
    if (!rect) return undefined;
    const read = (name: string) => (num(attr(rect, name)) ?? 0) / 100000;
    const crop = { left: read('l'), top: read('t'), right: read('r'), bottom: read('b') };
    return crop.left || crop.top || crop.right || crop.bottom ? crop : undefined;
  }

  private drawing(node: Element, context: Context, props: RunProps, out: Inline[]): void {
    const inline = child(node, 'inline');
    const anchor = child(node, 'anchor');
    const frame = inline ?? anchor;
    if (!frame) return;
    if (attr(child(frame, 'docPr'), 'hidden') === '1') return;

    const extent = child(frame, 'extent');
    const [w, h] = [emu(num(attr(extent, 'cx'))) ?? 0, emu(num(attr(extent, 'cy'))) ?? 0];
    const graphic = path(frame, 'graphic', 'graphicData');
    const rotation = this.rootRotation(graphic);
    // A drawing turned on its side takes the room of its box turned about the
    // middle, though its extent and offset tell of the box before the turn.
    const onSide = onItsSide(rotation);
    const [width, height] = onSide ? [h, w] : [w, h];
    const [dx, dy] = [(width - w) / 2, (height - h) / 2];
    const shapes = this.graphicShapes(graphic, context, w, h).map((shape) => ({ ...shape, x: shape.x + dx, y: shape.y + dy }));
    const effect = effectSides(frame);
    const click = path(frame, 'docPr', 'hlinkClick') ?? path(frame, 'graphic', 'graphicData', 'pic', 'nvPicPr', 'cNvPr', 'hlinkClick');
    const id = attr(click, 'r:id') ?? attr(click, 'id');
    const link = (id ? linkTo(context.links.get(id)) : undefined) ?? props.link;

    if (inline) {
      if (shapes.length > 0) out.push({ kind: 'drawing', link, width, height, shapes, around: effect, props });
      return;
    }

    const position = (name: 'positionH' | 'positionV'): AnchorPosition => {
      const node2 = child(anchor, name);
      const offset = child(node2, 'posOffset');
      const align = child(node2, 'align');
      return {
        from: attr(node2, 'relativeFrom') ?? (name === 'positionH' ? 'column' : 'paragraph'),
        offset: offset ? (emu(num(offset.textContent)) ?? 0) - (name === 'positionH' ? dx : dy) : undefined,
        align: align?.textContent ?? undefined,
      };
    };

    const wrapNode = children(anchor).find((next) => localName(next).startsWith('wrap'));
    const wrapName = wrapNode ? localName(wrapNode).slice(4) : 'None';
    const wrap: Anchor['wrap'] = ({ None: 'none', Square: 'square', Tight: 'tight', Through: 'through', TopAndBottom: 'topAndBottom' } as const)[
      wrapName as 'None'
    ] as Anchor['wrap'] | undefined ?? 'none';

    const side = attr(wrapNode, 'wrapText');
    const wrapSide = side === 'left' || side === 'right' || side === 'largest' ? side : 'bothSides';

    // The polygon is in 1/21600ths of the object's box and may reach past it;
    // it turns with the object.
    const outset = { top: 0, bottom: 0, left: 0, right: 0 };
    let outline: Anchor['polygon'];
    const polygon = child(wrapNode, 'wrapPolygon');
    if (polygon && (wrap === 'tight' || wrap === 'through') && width > 0 && height > 0) {
      const turned = turnTo(width / 2, height / 2, rotation);
      const points = children(polygon).map((point) => {
        const x = ((num(attr(point, 'x')) ?? 0) / 21600) * w - w / 2;
        const y = ((num(attr(point, 'y')) ?? 0) / 21600) * h - h / 2;
        return { x: turned[0] * x + turned[2] * y + turned[4], y: turned[1] * x + turned[3] * y + turned[5] };
      });
      if (points.length > 2) outline = points;
      if (points.length > 0) {
        const xs = points.map((point) => point.x);
        const ys = points.map((point) => point.y);
        outset.left = Math.max(0, -Math.min(...xs));
        outset.right = Math.max(0, Math.max(...xs) - width);
        outset.top = Math.max(0, -Math.min(...ys));
        outset.bottom = Math.max(0, Math.max(...ys) - height);
      }
    } else {
      Object.assign(outset, effect);
    }

    const simple = attr(anchor, 'simplePos') === '1';
    const simplePos = child(anchor, 'simplePos');

    out.push({
      kind: 'anchor',
      anchor: {
        link,
        behind: attr(anchor, 'behindDoc') === '1',
        z: num(attr(anchor, 'relativeHeight')) ?? 0,
        h: simple ? { from: 'page', offset: (emu(num(attr(simplePos, 'x'))) ?? 0) - dx } : position('positionH'),
        v: simple ? { from: 'page', offset: (emu(num(attr(simplePos, 'y'))) ?? 0) - dy } : position('positionV'),
        width,
        height,
        wrap,
        wrapSide,
        outset,
        effect,
        polygon: outline,
        distance: {
          top: emu(num(attr(anchor, 'distT'))) ?? 0,
          bottom: emu(num(attr(anchor, 'distB'))) ?? 0,
          left: emu(num(attr(anchor, 'distL'))) ?? 0,
          right: emu(num(attr(anchor, 'distR'))) ?? 0,
        },
        shapes,
      },
    });
  }

  private rootRotation(graphic: Element | undefined): number {
    const root = children(graphic).find((node) => ['pic', 'wsp', 'wgp'].includes(localName(node)));
    return this.xfrm(child(root, root && localName(root) === 'wgp' ? 'grpSpPr' : 'spPr')).rotation;
  }

  /** Shapes of a graphic, in the drawing's own frame (0,0)–(width,height). */
  private graphicShapes(graphic: Element | undefined, context: Context, width: number, height: number): Shape[] {
    if (!graphic) return [];
    const out: Shape[] = [];
    for (const node of children(graphic)) {
      const name = localName(node);
      const frame = { x: 0, y: 0, w: width, h: height };
      if (name === 'pic') this.picture(node, context, frame, out);
      else if (name === 'wsp') this.shape(node, context, frame, out);
      else if (name === 'wgp') this.group(node, context, frame, out);
    }
    return out;
  }

  private xfrm(spPr: Element | undefined) {
    const xfrm = child(spPr, 'xfrm');
    const off = child(xfrm, 'off');
    const ext = child(xfrm, 'ext');
    return {
      x: emu(num(attr(off, 'x'))) ?? 0,
      y: emu(num(attr(off, 'y'))) ?? 0,
      w: emu(num(attr(ext, 'cx'))),
      h: emu(num(attr(ext, 'cy'))),
      rotation: (num(attr(xfrm, 'rot')) ?? 0) / 60000,
      flipH: attr(xfrm, 'flipH') === '1',
      flipV: attr(xfrm, 'flipV') === '1',
      chOff: child(xfrm, 'chOff'),
      chExt: child(xfrm, 'chExt'),
    };
  }

  private picture(node: Element, context: Context, frame: { x: number; y: number; w: number; h: number }, out: Shape[]) {
    const blipFill = child(node, 'blipFill');
    const blip = child(blipFill, 'blip');
    const image = this.image(context.rels, attr(blip, 'r:embed') ?? attr(blip, 'embed'));
    if (!image) return;
    const xfrm = this.xfrm(child(node, 'spPr'));
    out.push({ kind: 'picture', ...frame, image, crop: this.crop(blipFill), rotation: xfrm.rotation, flipH: xfrm.flipH, flipV: xfrm.flipV });
  }

  private group(node: Element, context: Context, frame: { x: number; y: number; w: number; h: number }, into: Shape[]) {
    const out: Shape[] = [];
    const xfrm = this.xfrm(child(node, 'grpSpPr'));
    const chOffX = emu(num(attr(xfrm.chOff, 'x'))) ?? 0;
    const chOffY = emu(num(attr(xfrm.chOff, 'y'))) ?? 0;
    const chW = emu(num(attr(xfrm.chExt, 'cx'))) || xfrm.w || frame.w;
    const chH = emu(num(attr(xfrm.chExt, 'cy'))) || xfrm.h || frame.h;
    const sx = frame.w / (chW || 1);
    const sy = frame.h / (chH || 1);

    // Children are positioned in the group's child space; map them into ours.
    const to = { x: frame.x - chOffX * sx, y: frame.y - chOffY * sy, sx, sy };

    for (const next of children(node)) {
      const name = localName(next);
      if (name === 'grpSpPr' || name === 'cNvGrpSpPr' || name === 'cNvPr') continue;
      const spPr = child(next, name === 'grpSp' ? 'grpSpPr' : 'spPr');
      const box = this.xfrm(spPr);
      const childFrame = stretched({ x: box.x, y: box.y, w: box.w ?? 0, h: box.h ?? 0 }, box.rotation, to);
      if (name === 'pic') this.picture(next, context, childFrame, out);
      else if (name === 'wsp') this.shape(next, context, childFrame, out);
      else if (name === 'grpSp') this.group(next, context, childFrame, out);
      else if (name === 'AlternateContent') {
        const choice = child(next, 'Choice');
        if (choice) this.group(choice, context, frame, out);
      }
    }

    const group = { ...frame, rot: xfrm.rotation, flipH: xfrm.flipH, flipV: xfrm.flipV };
    into.push(
      ...out.map((shape) => {
        const { rot, ...box } = withinGroup({ ...shape, rot: shape.rotation }, group);
        return { ...shape, ...box, rotation: rot };
      }),
    );
  }

  private color(node: Element | undefined): { color: string; opacity: number } | null | undefined {
    if (!node) return undefined;
    const name = localName(node);
    if (name === 'noFill') return null;
    let colorNode: Element | undefined;
    if (name === 'solidFill') colorNode = children(node)[0];
    else if (name === 'gradFill') colorNode = children(child(child(node, 'gsLst'), 'gs'))[0];
    else colorNode = node;
    if (!colorNode) return undefined;

    const kind = localName(colorNode);
    let hex: string | undefined;
    if (kind === 'srgbClr') hex = `#${(attr(colorNode, 'val') ?? '000000').toUpperCase()}`;
    else if (kind === 'schemeClr') hex = this.theme.colors[attr(colorNode, 'val') ?? ''] ?? '#000000';
    else if (kind === 'sysClr') hex = `#${(attr(colorNode, 'lastClr') ?? '000000').toUpperCase()}`;
    else if (kind === 'prstClr') hex = attr(colorNode, 'val') === 'white' ? '#FFFFFF' : '#000000';
    if (!hex) return undefined;

    let opacity = 1;
    let [r, g, b] = [1, 3, 5].map((i) => parseInt(hex!.slice(i, i + 2), 16) / 255);
    for (const mod of children(colorNode)) {
      const amount = (num(attr(mod, 'val')) ?? 100000) / 100000;
      switch (localName(mod)) {
        case 'lumMod':
        case 'lumOff': {
          const [h, s, l] = rgbToHsl(r, g, b);
          const nextL = localName(mod) === 'lumMod' ? l * amount : Math.min(1, l + amount);
          [r, g, b] = hslToRgb(h, s, nextL);
          break;
        }
        case 'shade':
          [r, g, b] = [r * amount, g * amount, b * amount];
          break;
        case 'tint':
          [r, g, b] = [r + (1 - r) * (1 - amount), g + (1 - g) * (1 - amount), b + (1 - b) * (1 - amount)];
          break;
        case 'alpha':
          opacity = amount;
          break;
      }
    }
    const toHex = (value: number) => Math.round(Math.max(0, Math.min(1, value)) * 255).toString(16).padStart(2, '0');
    return { color: `#${toHex(r)}${toHex(g)}${toHex(b)}`.toUpperCase(), opacity };
  }

  private shape(node: Element, context: Context, frame: { x: number; y: number; w: number; h: number }, out: Shape[]) {
    const spPr = child(node, 'spPr');
    const xfrm = this.xfrm(spPr);
    const geometry = readGeometry(spPr) ?? { preset: 'rect', adjust: {} };
    const style = child(node, 'style');

    let fill: ShapeFill | undefined = undefined;
    for (const next of children(spPr)) {
      const name = localName(next);
      if (name === 'noFill' || name === 'solidFill' || name === 'gradFill') {
        fill = this.color(next) ?? null;
      }
    }
    if (fill === undefined) {
      const fillRef = child(style, 'fillRef');
      fill = fillRef && (num(attr(fillRef, 'idx')) ?? 0) > 0 ? (this.color(children(fillRef)[0]) ?? null) : null;
    }

    const ln = child(spPr, 'ln');
    let stroke: ShapeBox['stroke'] = null;
    const lineFill = children(ln).find((next) => ['noFill', 'solidFill', 'gradFill'].includes(localName(next)));
    const lnRef = child(style, 'lnRef');
    const refIndex = num(attr(lnRef, 'idx')) ?? 0;
    const lineColor = lineFill ? this.color(lineFill) : refIndex > 0 ? this.color(children(lnRef)[0]) : null;
    if (lineColor) {
      const width = emu(num(attr(ln, 'w'))) ?? this.theme.lineWidths[refIndex - 1] ?? 0.75;
      stroke = {
        color: lineColor.color,
        opacity: lineColor.opacity,
        width,
        dash: DASHES[attr(child(ln, 'prstDash'), 'val') ?? '']?.map((part) => part * width),
        head: readLineEnd(child(ln, 'headEnd')),
        tail: readLineEnd(child(ln, 'tailEnd')),
      };
    }

    const box: ShapeBox = {
      kind: 'box',
      ...frame,
      geometry,
      fill,
      stroke,
      rotation: xfrm.rotation,
      flipH: xfrm.flipH,
      flipV: xfrm.flipV,
    };

    const textBox = path(node, 'txbx', 'txbxContent');
    if (textBox) {
      const bodyPr = child(node, 'bodyPr');
      const inset = (name: string, fallback: number) => emu(num(attr(bodyPr, name))) ?? fallback;
      const anchorValue = attr(bodyPr, 'anchor');
      box.text = {
        blocks: this.story(this.within(() => this.blocks(textBox, { rels: context.rels, links: context.links }))),
        insets: { left: inset('lIns', 7.2), top: inset('tIns', 3.6), right: inset('rIns', 7.2), bottom: inset('bIns', 3.6) },
        anchor: anchorValue === 'ctr' ? 'center' : anchorValue === 'b' ? 'bottom' : 'top',
        grows: child(bodyPr, 'spAutoFit') !== undefined,
        turn: textTurn({ vert: attr(bodyPr, 'vert') ?? undefined, rot: attr(bodyPr, 'rot') ?? undefined, upright: attr(bodyPr, 'upright') ?? undefined }),
      };
    }

    out.push(box);
  }
}

/**
 * Room above and below web page boxes, given to the first and last paragraph
 * in each. It does not add up with the paragraph's own space, nor with that of
 * the boxes inside: the largest counts. Measured in Word.
 */
function spaceBoxes(blocks: Block[]): Block[] {
  blocks.forEach((block, index) => {
    if (block.kind !== 'paragraph' || !block.boxes) return;
    const beyond = (neighbour: Block | undefined) => block.boxes!.filter((box) => !neighbour?.boxes?.includes(box));
    const { props } = block;
    const top = Math.max(0, ...beyond(blocks[index - 1]).map((box) => box.top));
    const bottom = Math.max(0, ...beyond(blocks[index + 1]).map((box) => box.bottom));
    if (top > (props.beforeAuto ? 14 : (props.before ?? 0))) Object.assign(props, { before: top, beforeAuto: false });
    if (bottom > (props.afterAuto ? 14 : (props.after ?? 0))) Object.assign(props, { after: bottom, afterAuto: false });
  });
  return blocks;
}

/**
 * A paragraph whose mark is hidden is not a paragraph in Word's layout: its
 * content runs on into the next paragraph, which supplies the formatting.
 */
function joinHiddenMarks(blocks: Block[]): Block[] {
  const out: Block[] = [];
  for (let index = 0; index < blocks.length; index++) {
    const block = blocks[index];
    const next = blocks[index + 1];
    if (block.kind === 'paragraph' && block.mark.vanish && next?.kind === 'paragraph') {
      // A hidden mark (a style separator) runs the two paragraphs together.
      // The joined paragraph is laid out with the first one's formatting —
      // measured: a Heading 1 joined to a Normal paragraph kept 1.5 spacing
      // and its keep-with-next. Its number shows, though its mark is hidden;
      // with nothing in it, it leaves no trace but the count of its list.
      if (block.inlines.length === 0) continue;
      const label = block.label && { ...block.label, props: { ...block.label.props, vanish: undefined } };
      blocks[index + 1] = { ...block, label, inlines: [...block.inlines, ...next.inlines], mark: next.mark };
      continue;
    }
    out.push(block);
  }
  return out;
}

/**
 * An equation with a line to itself is set large and centred; one with
 * anything beside it, even a space, is set small in the text. Measured: Word
 * goes by that alone, whether or not the equation is marked as a paragraph
 * of its own (`m:oMathPara`).
 */
function displayMath(inlines: Inline[]): void {
  let line: Inline[] = [];
  const settle = () => {
    if (line.length > 0 && line.every((inline) => inline.kind === 'math')) for (const inline of line) if (inline.kind === 'math') inline.display = true;
    line = [];
  };
  for (const inline of inlines) {
    if (inline.kind === 'break') settle();
    else if (inline.kind !== 'anchor') line.push(inline);
  }
  settle();
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h =
    max === r ? ((g - b) / d + (g < b ? 6 : 0)) / 6 : max === g ? ((b - r) / d + 2) / 6 : ((r - g) / d + 4) / 6;
  return [h, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l, l, l];
  const hue = (p: number, q: number, t: number) => {
    const u = t < 0 ? t + 1 : t > 1 ? t - 1 : t;
    if (u < 1 / 6) return p + (q - p) * 6 * u;
    if (u < 1 / 2) return q;
    if (u < 2 / 3) return p + (q - p) * (2 / 3 - u) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [hue(p, q, h + 1 / 3), hue(p, q, h), hue(p, q, h - 1 / 3)];
}

export function readDocx(buffer: ArrayBuffer): DocxDocument {
  let files: Files;
  try {
    files = unzipSync(new Uint8Array(buffer));
  } catch {
    throw new Error('Berkas ini bukan arsip .docx yang valid');
  }
  return new Parser(files).document();
}
