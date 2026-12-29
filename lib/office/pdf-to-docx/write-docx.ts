/**
 * Turns the layout model into a Word document that lands every element where
 * the PDF had it.
 *
 * Word has no absolute positioning for flowing content, so position is
 * reproduced the way a careful typist would: exact line spacing measured from
 * the PDF, and paragraph spacing computed from the gap to the element above.
 * The constants below were measured against Word itself rather than taken
 * from the specification — see `WORD_BASELINE` in particular.
 *
 * `docx` is passed in rather than imported so the browser can keep loading it
 * lazily, only when this tool is opened.
 */

import type * as Docx from 'docx';
import type { Link } from '@/lib/pdf/page-content';
import type {
  Block,
  Border,
  DocumentModel,
  FigureBlock,
  FooterModel,
  ParagraphBlock,
  StyledRun,
  TableBlock,
  TableCell,
} from './model';

type DocxModule = typeof Docx;

export interface RasterImage {
  data: Uint8Array;
  type: 'jpg' | 'png';
}

/**
 * With "exactly" line spacing, Word puts the baseline at 80% of the line
 * height from the top of the line box — for every font and size. Measured by
 * rendering test documents through Word and reading the baselines back.
 */
const WORD_BASELINE = 0.8;

/** Word's paragraph mark under an inline picture adds a sliver of descent. */
const PICTURE_DESCENT = 0.3;

/** Height of a paragraph that only anchors a picture to the page, in points. */
const ANCHOR = 1;

const twips = (points: number) => Math.round(points * 20);
const pixels = (points: number) => Math.max(1, Math.round((points * 96) / 72));
const emu = (points: number) => Math.round(points * 12700);
const hex = (color: string) => color.replace('#', '').toUpperCase();

interface Flow {
  /** Where Word's previous element ended, in page points. */
  cursor: number;
  /** Page the cursor is on. */
  page: number;
  /**
   * Space after the last paragraph. Word does not add it to the space before the
   * next one: the larger of the two counts.
   */
  after?: number;
}

type Child = Docx.Paragraph | Docx.Table;

export function buildDocx(
  sections: DocumentModel[],
  images: Map<FigureBlock, RasterImage>,
  docx: DocxModule,
): Docx.Document {
  const {
    AlignmentType,
    BorderStyle,
    BookmarkEnd,
    BookmarkStart,
    Document,
    ExternalHyperlink,
    Footer,
    Header,
    HeightRule,
    HorizontalPositionRelativeFrom,
    ImageRun,
    InternalHyperlink,
    LineRuleType,
    PageNumber,
    PageOrientation,
    Paragraph,
    RunProperties,
    ShadingType,
    Tab,
    Table,
    TableCell: DocxTableCell,
    TableLayoutType,
    TableRow,
    TabStopType,
    TextRun,
    TextWrappingType,
    VerticalAlign,
    VerticalPositionRelativeFrom,
    WidthType,
  } = docx;

  // instanceof rather than constructor.name: the browser bundle minifies names.
  const lastIsTable = (children: Child[]) => children[children.length - 1] instanceof Table;

  /* ------------------------------------------------------------ runs */

  /** A formula in the line, lowered so that its baseline meets that of the text. */
  const formulaRun = ({ figure, below }: NonNullable<StyledRun['picture']>) => {
    const image = images.get(figure);
    if (!image) return [];
    const { x0, y0, x1, y1 } = figure.rect;
    const run = new ImageRun({
      type: image.type,
      data: image.data,
      transformation: { width: pixels(x1 - x0), height: pixels(y1 - y0) },
    });
    // The library gives a picture's run no properties, though Word knows them.
    const lowered = new RunProperties({ position: `${-Math.round(below * 2) / 2}pt` });
    (run as unknown as { root: unknown[] }).root.unshift(lowered);
    return [run];
  };

  const textRun = (run: StyledRun & { pageField?: boolean }): (Docx.TextRun | Docx.ImageRun)[] => {
    if (run.picture) return formulaRun(run.picture);
    const base = {
      font: run.font.family,
      size: Math.max(2, Math.round(run.size * 2)),
      bold: run.font.bold || undefined,
      italics: run.font.italic || undefined,
      color: run.color && run.color !== '#000000' ? hex(run.color) : undefined,
      underline: run.underline ? {} : undefined,
      highlight: run.highlight ? ('yellow' as const) : undefined,
      subScript: run.script === 'sub' || undefined,
      superScript: run.script === 'super' || undefined,
    };

    if (run.pageField) return [new TextRun({ ...base, children: [PageNumber.CURRENT] })];

    // A tab has to be its own element; a literal \t in text is not one.
    const parts = run.text.split('\t');
    const children: (string | Docx.Tab)[] = [];
    parts.forEach((part, index) => {
      if (index > 0) children.push(new Tab());
      if (part) children.push(part);
    });
    return [new TextRun({ ...base, children })];
  };

  const bookmarks = bookmarksOf(sections);
  /** Runs that a link goes over, made one; without a place to lead to they stay as they are. */
  const linked = (link: Link | undefined, children: Docx.ParagraphChild[]): Docx.ParagraphChild[] => {
    if (link?.url) return [new ExternalHyperlink({ link: link.url, children })];
    const anchor = link && bookmarks.names.get(link.key);
    return anchor ? [new InternalHyperlink({ anchor, children })] : children;
  };

  const textRuns = (runs: (StyledRun & { pageField?: boolean })[]): Docx.ParagraphChild[] => {
    const out: Docx.ParagraphChild[] = [];
    for (let from = 0, to = 0; from < runs.length; from = to) {
      const { link } = runs[from];
      while (to < runs.length && runs[to].link?.key === link?.key) to++;
      out.push(...linked(link, runs.slice(from, to).flatMap(textRun)));
    }
    return out;
  };

  /** The places in the document that links lead to, at the start of the paragraph there. The library's own bookmarks all get the same number. */
  let numbered = 0;
  const marks = (block: Block) =>
    (bookmarks.at.get(block) ?? []).flatMap((name) => {
      const id = ++numbered;
      return [new BookmarkStart(name, id), new BookmarkEnd(id)] as unknown as Docx.ParagraphChild[];
    });

  const alignment = (align: ParagraphBlock['align']) =>
    align === 'center'
      ? AlignmentType.CENTER
      : align === 'right'
        ? AlignmentType.RIGHT
        : align === 'justify'
          ? AlignmentType.JUSTIFIED
          : AlignmentType.LEFT;

  const tabStops = (paragraph: { tabs: ParagraphBlock['tabs'] }) =>
    paragraph.tabs.map((tab) => ({
      type:
        tab.alignment === 'right'
          ? TabStopType.RIGHT
          : tab.alignment === 'center'
            ? TabStopType.CENTER
            : TabStopType.LEFT,
      position: twips(tab.position),
      leader: tab.leader === 'dot' ? ('dot' as const) : undefined,
    }));

  /** An empty paragraph of an exact height — how Word is told "leave this gap". */
  const spacer = (gap: number, pageBreak = false) =>
    new Paragraph({
      children: [],
      pageBreakBefore: pageBreak || undefined,
      spacing: { before: 0, after: 0, line: twips(Math.max(0.5, gap)), lineRule: LineRuleType.EXACT },
      run: { size: 2 },
      widowControl: false,
    });

  /* ------------------------------------------------------ paragraphs */

  /** What a formula in the last line needs below it, or Word cuts it off there. */
  const roomBelow = ({ below = 0, lineHeight }: ParagraphBlock) => Math.max(0, below - (1 - WORD_BASELINE) * lineHeight + 0.3);

  const paragraphOf = (block: ParagraphBlock, before: number, pageBreak: boolean, stretch = false): Docx.Paragraph => {
    if (block.rule) {
      return new Paragraph({
        children: [],
        pageBreakBefore: pageBreak || undefined,
        // Word reads a negative distance as an enormous one.
        spacing: { before: twips(Math.max(0, before)), after: 0, line: twips(1), lineRule: LineRuleType.EXACT },
        indent: { left: twips(block.indentLeft), right: twips(block.indentRight) },
        border: {
          bottom: {
            style: BorderStyle.SINGLE,
            size: Math.max(2, Math.min(96, Math.round(block.rule.thickness * 8))),
            color: hex(block.rule.color),
            space: 0,
          },
        },
        run: { size: 2 },
        widowControl: false,
      });
    }

    const firstLine = block.firstLine;
    return new Paragraph({
      // Word leaves the last line of a paragraph ragged, but stretches one that
      // ends in a line break.
      children: [...marks(block), ...textRuns(block.runs), ...(stretch ? [new TextRun({ break: 1 })] : [])],
      alignment: stretch ? AlignmentType.JUSTIFIED : alignment(block.align),
      pageBreakBefore: pageBreak || undefined,
      indent: {
        left: twips(block.indentLeft),
        right: Math.abs(block.indentRight) > 0.25 && !(stretch && block.indentRight < 0 && block.lineCount === 1) ? twips(block.indentRight) : undefined,
        firstLine: firstLine > 0.5 ? twips(firstLine) : undefined,
        hanging: firstLine < -0.5 ? twips(-firstLine) : undefined,
      },
      spacing: {
        before: twips(Math.max(0, before)),
        after: block.below ? twips(roomBelow(block)) : 0,
        line: twips(block.lineHeight),
        lineRule: LineRuleType.EXACT,
      },
      tabStops: block.tabs.length > 0 ? tabStops(block) : undefined,
      // Widow control would move lines between pages that the PDF kept
      // together, shifting everything after them.
      widowControl: false,
    });
  };

  /* --------------------------------------------------------- figures */

  const figureOf = (
    block: FigureBlock,
    container: { left: number; right: number },
    before: number,
    pageBreak: boolean,
  ): Docx.Paragraph | null => {
    const image = images.get(block);
    if (!image) return null;

    const w = block.rect.x1 - block.rect.x0;
    const h = block.rect.y1 - block.rect.y0;

    if (block.fullPage || block.floating) {
      return new Paragraph({
        children: [
          ...marks(block),
          new ImageRun({
            type: image.type,
            data: image.data,
            transformation: { width: pixels(w), height: pixels(h) },
            floating: {
              horizontalPosition: { relative: HorizontalPositionRelativeFrom.PAGE, offset: emu(block.rect.x0) },
              verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, offset: emu(block.rect.y0) },
              behindDocument: !block.inFront,
              allowOverlap: true,
              wrap: { type: TextWrappingType.NONE },
            },
          }),
        ],
        pageBreakBefore: pageBreak || undefined,
        spacing: { before: 0, after: 0, line: twips(ANCHOR), lineRule: LineRuleType.EXACT },
        run: { size: 2 },
        widowControl: false,
      });
    }

    const middle = (block.rect.x0 + block.rect.x1) / 2;
    // Word cannot centre a picture wider than its column: it pins it to the left
    // margin instead, cutting off the right side. An indent places it exactly.
    const centered =
      w <= container.right - container.left + 1 &&
      Math.abs(middle - (container.left + container.right) / 2) <= 3;

    return new Paragraph({
      children: [
        ...marks(block),
        ...linked(block.link, [
          new ImageRun({
            type: image.type,
            data: image.data,
            transformation: { width: pixels(w), height: pixels(h) },
          }),
        ]),
      ],
      alignment: centered ? AlignmentType.CENTER : AlignmentType.LEFT,
      indent: centered ? undefined : { left: twips(block.rect.x0 - container.left) },
      pageBreakBefore: pageBreak || undefined,
      spacing: { before: twips(Math.max(0, before)), after: 0 },
      // A 1pt paragraph mark keeps the line exactly as tall as the picture.
      run: { size: 2 },
      widowControl: false,
    });
  };

  /* ---------------------------------------------------------- tables */

  const border = (value: Border | null) =>
    value
      ? {
          style: BorderStyle.SINGLE,
          size: Math.max(2, Math.min(96, Math.round(value.width * 8))),
          color: hex(value.color),
        }
      : { style: BorderStyle.NONE, size: 0, color: 'auto' };

  const tableOf = (block: TableBlock, container: { left: number; right: number }): Docx.Table => {
    const edges = block.columnEdges;
    const widths = edges.slice(1).map((edge, index) => edge - edges[index]);

    const rows = block.rows.map((row) => {
      const topBorder = Math.max(0, ...row.cells.map((cell) => cell.borders.top?.width ?? 0));
      const bottomBorder = Math.max(0, ...row.cells.map((cell) => cell.borders.bottom?.width ?? 0));

      const cells = row.cells.map((cell) => {
        const padding = cell.padding ?? block.cellPadding;
        const inner = { left: cell.rect.x0 + padding, right: cell.rect.x1 - padding };
        const start = cell.rect.y0 + (cell.borders.top?.width ?? 0) / 2;
        const children = renderCell(cell, inner, start);

        return new DocxTableCell({
          children,
          columnSpan: cell.columnSpan > 1 ? cell.columnSpan : undefined,
          rowSpan: cell.rowSpan > 1 ? cell.rowSpan : undefined,
          width: { size: twips(cell.rect.x1 - cell.rect.x0), type: WidthType.DXA },
          margins:
            cell.padding !== undefined
              ? { left: twips(cell.padding), right: twips(cell.padding), marginUnitType: WidthType.DXA }
              : undefined,
          shading: cell.fill ? { fill: hex(cell.fill), type: ShadingType.CLEAR, color: 'auto' } : undefined,
          borders: {
            top: border(cell.borders.top),
            bottom: border(cell.borders.bottom),
            left: border(cell.borders.left),
            right: border(cell.borders.right),
          },
          verticalAlign:
            cell.verticalAlign === 'center'
              ? VerticalAlign.CENTER
              : cell.verticalAlign === 'bottom'
                ? VerticalAlign.BOTTOM
                : VerticalAlign.TOP,
        });
      });

      return new TableRow({
        children: cells,
        // Word adds the borders to the declared height; the PDF measures
        // between border centres.
        height: {
          value: twips(Math.max(1, row.height - (topBorder + bottomBorder) / 2)),
          rule: HeightRule.ATLEAST,
        },
      });
    });

    const none = { style: BorderStyle.NONE, size: 0, color: 'auto' };

    return new Table({
      rows,
      columnWidths: widths.map(twips),
      width: { size: twips(edges[edges.length - 1] - edges[0]), type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      indent: { size: twips(edges[0] - container.left), type: WidthType.DXA },
      margins: {
        left: twips(block.cellPadding),
        right: twips(block.cellPadding),
        top: 0,
        bottom: 0,
      },
      borders: { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none },
    });
  };

  /* ---------------------------------------------------- flow layout */

  /**
   * Emits blocks into a container (the page body or a table cell), turning
   * the gap above each block into Word spacing.
   */
  function renderFlow(
    blocks: Block[],
    container: { left: number; right: number },
    flow: Flow,
    options: { pageStarts?: Set<Block>; topMargin?: number; stretched?: Set<Block> } = {},
  ): Child[] {
    const out: Child[] = [];

    blocks.forEach((block) => {
      const startsPage = options.pageStarts?.has(block) ?? false;
      if (startsPage) {
        flow.cursor = options.topMargin ?? 0;
        flow.page = block.page;
      }
      const after = startsPage ? 0 : (flow.after ?? 0);
      flow.after = 0;

      // Its paragraph only anchors the picture; the text carries on from where
      // it was.
      if (block.kind === 'figure' && block.floating) {
        const anchor = figureOf(block, container, 0, startsPage);
        if (anchor) out.push(anchor);
        flow.cursor += ANCHOR + after;
        return;
      }

      const top = topOf(block);
      let gap = top - flow.cursor;
      let pageBreak = startsPage;
      // Word cannot move a block up over the one before it, so what overlaps
      // comes out this much lower. The next empty space makes up for it.
      const late = Math.max(0, after - gap);

      // Word drops "space before" on the first paragraph after a page break,
      // and a table cannot carry one at all — so either case gets a spacer
      // paragraph of exactly the needed height.
      const needsSpacer = block.kind === 'table' ? gap - after > 0.3 || startsPage || lastIsTable(out) : startsPage && gap > 0.5;
      if (needsSpacer) {
        out.push(spacer(Math.max(0.5, gap - after), pageBreak));
        flow.cursor += Math.max(0.5, gap);
        gap = 0;
        pageBreak = false;
      }

      if (block.kind === 'paragraph') {
        // Where the page runs late the extra line might not fit on it.
        out.push(paragraphOf(block, gap, pageBreak, late === 0 && options.stretched?.has(block)));
        flow.cursor = block.rule
          ? top + 1 + block.rule.thickness
          : block.lastBaseline + (1 - WORD_BASELINE) * block.lineHeight;
        flow.after = block.below ? roomBelow(block) : 0;
        flow.page = block.endPage;
      } else if (block.kind === 'figure') {
        const paragraph = figureOf(block, container, gap, pageBreak);
        if (paragraph) out.push(paragraph);
        flow.cursor = block.fullPage ? (options.topMargin ?? 0) + 1 : block.rect.y1 + PICTURE_DESCENT;
      } else {
        out.push(tableOf(block, container));
        const last = block.rows[block.rows.length - 1];
        const bottomBorder = Math.max(0, ...last.cells.map((cell) => cell.borders.bottom?.width ?? 0));
        flow.cursor = last.top + last.height + bottomBorder / 2;
        flow.page = block.endPage;
      }
      flow.cursor += late;
    });

    return out;
  }

  function renderCell(cell: TableCell, inner: { left: number; right: number }, start: number): Child[] {
    const flow: Flow = { cursor: start, page: 0 };
    const blocks = cell.blocks;

    // Vertically centred content is placed by Word; only the spacing between
    // its own paragraphs is ours to set.
    if (cell.verticalAlign !== 'top' && blocks.length > 0) flow.cursor = topOf(blocks[0]);

    const children = renderFlow(blocks, inner, flow);

    // Word requires a cell to end with a paragraph.
    if (children.length === 0 || lastIsTable(children)) children.push(spacer(1));
    return children;
  }

  /* -------------------------------------------------------- document */

  const withFooter = sections.some((model) => model.footer);
  const withHeader = sections.some((model) => model.header);

  const sectionOf = (model: DocumentModel, index: number): Docx.ISectionOptions => {
    const contentLeft = model.margins.left;

    // The top margin must sit at or above the first element of every page:
    // Word cannot use negative spacing, so anything that starts higher would be
    // pushed down and drag the whole page with it.
    const highest = Math.min(
      Number.POSITIVE_INFINITY,
      ...model.pages
        .map((page) => page.blocks.find((block) => !isFloating(block)))
        .filter((block) => block !== undefined && !isFullPage(block))
        .map((block) => topOf(block!)),
    );
    // Nor may it lie within the header: Word then starts the text below that,
    // lower than the distances here are measured from.
    const lastHeaderLine = model.header?.paragraphs.at(-1);
    const headerBottom = lastHeaderLine ? lastHeaderLine.baseline + (1 - WORD_BASELINE) * lastHeaderLine.lineHeight : 0;
    const topMargin = Math.max(0, Math.min(Math.max(model.margins.top, headerBottom), highest));

    for (const page of model.pages) fitLayoutRows(page.blocks);

    const pageStarts = new Set<Block>();
    const body: Block[] = [];
    for (const page of model.pages) {
      page.blocks.forEach((block, index) => {
        if (index === 0 && body.length > 0) pageStarts.add(block);
        body.push(block);
      });
    }

    // The line break that stretches the last line of a page takes a line of its
    // own, below it. The bottom margin makes room, as each page is broken anyway.
    const lowest = model.footer ? model.footer.top - 2 : model.pageHeight - Math.min(36, model.margins.bottom);
    const stretched = new Set<Block>();
    let bottomMargin = model.margins.bottom;
    for (const page of model.pages.slice(0, -1)) {
      const block = page.blocks.findLast((candidate) => !isFloating(candidate));
      if (block?.kind !== 'paragraph' || !block.goesOn) continue;
      const end = block.lastBaseline + (2 - WORD_BASELINE) * block.lineHeight + 2;
      if (end > lowest) continue;
      stretched.add(block);
      bottomMargin = Math.min(bottomMargin, model.pageHeight - end);
    }

    // Pages that begin with continued content (a paragraph or table carried over)
    // have no block of their own at the top — the flow breaks there naturally.
    const flow: Flow = { cursor: topMargin, page: model.pages[0]?.pageNumber ?? 1 };
    const children = renderFlow(
      body,
      { left: contentLeft, right: model.pageWidth - model.margins.right },
      flow,
      { pageStarts, topMargin, stretched },
    );
    // Word adds a full line after a table that ends the document, on a new page
    // if need be; a paragraph of our own takes no room.
    if (children.length === 0 || lastIsTable(children)) children.push(spacer(1));

    const firstPage = model.pages[0];
    const coverIsPicture = firstPage?.blocks.length === 1 && firstPage.blocks[0].kind === 'figure' && firstPage.blocks[0].fullPage;

    const chrome = (part: FooterModel | undefined, kind: 'footer' | 'header') => {
      if (!part) return undefined;
      const paragraphs = part.paragraphs.map((paragraph, index) => {
        const ruleAbove = kind === 'footer' && index === 0 && part.rule;
        const contentRight = model.pageWidth - model.margins.right;
        // A line that ends at the margin was set from there, though every page
        // number so far happened to be as wide.
        const atMargin = Math.abs(paragraph.right - contentRight) <= 1.5 && paragraph.indentLeft > model.pageWidth / 2;
        const align = paragraph.align === 'left' && paragraph.tabs.length === 0 && atMargin ? 'right' : paragraph.align;
        const off = paragraph.indentLeft + paragraph.right - contentLeft - contentRight;
        return new Paragraph({
          children: textRuns(paragraph.runs),
          alignment: align === 'left' ? undefined : alignment(align),
          // On the left it may run on into the margin: a wider number that wraps
          // makes the footer a line taller, and every page a line shorter.
          indent:
            align === 'right'
              ? { right: twips(contentRight - paragraph.right) }
              : align === 'center'
                ? { left: twips(Math.max(0, off)), right: twips(Math.max(0, -off)) }
                : { left: twips(paragraph.indentLeft - contentLeft), right: twips(-model.margins.right) },
          tabStops: paragraph.tabs.length
            ? tabStops({ tabs: paragraph.tabs.map((tab) => ({ ...tab, position: tab.position - contentLeft })) })
            : undefined,
          spacing: { before: 0, after: 0, line: twips(paragraph.lineHeight), lineRule: LineRuleType.EXACT },
          border: ruleAbove
            ? {
                top: {
                  style: part.rule!.double ? BorderStyle.THICK_THIN_SMALL_GAP : BorderStyle.SINGLE,
                  size: Math.max(4, Math.min(96, Math.round(part.rule!.thickness * 8))),
                  color: hex(part.rule!.color),
                  space: Math.max(
                    0,
                    Math.round(paragraph.baseline - WORD_BASELINE * paragraph.lineHeight - (part.rule!.y + part.rule!.thickness)),
                  ),
                },
              }
            : undefined,
          widowControl: false,
        });
      });
      return kind === 'footer' ? new Footer({ children: paragraphs }) : new Header({ children: paragraphs });
    };

    // A section without a footer of its own repeats the previous one's, unless it
    // is given an empty one; the same goes for headers.
    const footer = chrome(model.footer, 'footer') ?? (withFooter ? new Footer({ children: [spacer(1)] }) : undefined);
    const header = chrome(model.header, 'header') ?? (withHeader ? new Header({ children: [spacer(1)] }) : undefined);
    const lastFooterLine = model.footer?.paragraphs[model.footer.paragraphs.length - 1];
    const footerDistance = lastFooterLine
      ? Math.max(0, model.pageHeight - (lastFooterLine.baseline + (1 - WORD_BASELINE) * lastFooterLine.lineHeight))
      : Math.min(36, model.margins.bottom / 2);
    const firstHeaderLine = model.header?.paragraphs[0];
    const headerDistance = firstHeaderLine
      ? Math.max(0, firstHeaderLine.baseline - WORD_BASELINE * firstHeaderLine.lineHeight)
      : Math.min(36, topMargin / 2);

    const titlePage = Boolean(coverIsPicture || (model.footer && firstPage && !model.footer.pages.includes(firstPage.pageNumber)));

    // docx takes the sides of the upright sheet and swaps them for landscape.
    const landscape = model.pageWidth > model.pageHeight;
    const sides = [twips(model.pageWidth), twips(model.pageHeight)].sort((a, b) => a - b);
    const numbered = [model.footer, model.header].some((part) => part?.paragraphs.some(({ runs }) => runs.some((run) => run.pageField)));

    return {
      properties: {
        titlePage,
        page: {
          size: {
            width: sides[0],
            height: sides[1],
            orientation: landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
          },
          margin: {
            top: twips(topMargin),
            bottom: twips(bottomMargin),
            left: twips(model.margins.left),
            right: twips(model.margins.right),
            footer: twips(footerDistance),
            header: twips(headerDistance),
          },
          pageNumbers: index === 0 || numbered ? { start: Math.max(1, model.firstPageNumber) } : undefined,
        },
      },
      footers: footer ? { default: footer, first: titlePage ? new Footer({ children: [spacer(1)] }) : undefined } : undefined,
      headers: header ? { default: header, first: titlePage ? new Header({ children: [spacer(1)] }) : undefined } : undefined,
      children,
    };
  };

  const document = new Document({ creator: 'NusaPDF', sections: sections.map(sectionOf) });
  flattenSectionBreaks(document, docx);
  return document;
}

/**
 * docx ends each section with an empty paragraph of ordinary height, which on a
 * full page starts another one. The library offers no say in it, so its height
 * is set on the finished document.
 */
function flattenSectionBreaks(document: Docx.Document, { LineRuleType, ParagraphProperties, SectionProperties }: DocxModule): void {
  type Node = { root?: unknown[] };
  const nodes = (node: unknown) => ((node as Node | undefined)?.root ?? []) as Node[];
  const body = (document as unknown as { Document: { View: { Body: Node } } }).Document?.View?.Body;
  for (const paragraph of nodes(body)) {
    const ending = nodes(paragraph).find((child) => nodes(child).some((part) => part instanceof SectionProperties));
    const flat = new ParagraphProperties({
      spacing: { before: 0, after: 0, line: 1, lineRule: LineRuleType.EXACT },
      run: { size: 2 },
    });
    ending?.root?.unshift(...nodes(flat));
  }
}

/**
 * A borderless layout table's row is measured from its content's glyphs, but
 * Word places a first line by its line box, which starts higher. Growing the
 * row upward to that line box keeps the content where it was instead of
 * pushing it down by the difference.
 */
function fitLayoutRows(blocks: Block[]): void {
  for (const block of blocks) {
    if (block.kind !== 'table') continue;
    for (const row of block.rows) {
      for (const cell of row.cells) fitLayoutRows(cell.blocks);
      if (!block.layout) continue;
      const tops = row.cells.filter((cell) => cell.blocks.length > 0).map((cell) => topOf(cell.blocks[0]));
      const needed = Math.min(row.top, ...tops);
      if (needed < row.top) {
        row.height += row.top - needed;
        row.top = needed;
        for (const cell of row.cells) cell.rect = { ...cell.rect, y0: needed };
      }
    }
    if (block.layout) block.rect = { ...block.rect, y0: block.rows[0].top };
  }
}

/** The paragraphs and pictures of some blocks, those in tables too, in order. */
function piecesOf(blocks: Block[]): (ParagraphBlock | FigureBlock)[] {
  return blocks.flatMap((block) => (block.kind === 'table' ? block.rows.flatMap((row) => row.cells.flatMap((cell) => piecesOf(cell.blocks))) : [block]));
}

/**
 * Names for the places links lead to, and the paragraphs they are at: the first
 * one that starts below the place, as a link to a heading leads to just above it.
 */
function bookmarksOf(sections: DocumentModel[]): { names: Map<string, string>; at: Map<Block, string[]> } {
  const pieces = sections.flatMap(({ pages }) => pages.flatMap(({ blocks }) => piecesOf(blocks)));
  const chrome = sections.flatMap(({ header, footer }) => [header, footer].flatMap((part) => part?.paragraphs.flatMap(({ runs }) => runs) ?? []));
  const links = [
    ...pieces.flatMap((piece) => (piece.kind === 'paragraph' ? piece.runs.map(({ link }) => link) : [piece.link])),
    ...chrome.map(({ link }) => link),
  ];

  const names = new Map<string, string>();
  const at = new Map<Block, string[]>();
  for (const link of links) {
    if (link?.page === undefined || names.has(link.key)) continue;
    const { page, y = 0 } = link;
    const start = (piece: ParagraphBlock | FigureBlock) => (piece.kind === 'paragraph' ? piece.firstBaseline : piece.rect.y1);
    const flowing = pieces.filter((piece) => piece.page === page && !isFloating(piece) && (piece.kind === 'figure' || piece.runs.length > 0));
    const below = flowing.filter((piece) => start(piece) > y);
    // A page may hold nothing but the rest of a paragraph from the one before.
    const target = below.length > 0
      ? below.reduce((best, piece) => (start(piece) < start(best) - 0.5 ? piece : best))
      : (flowing.at(-1) ?? pieces.find((piece) => piece.page === page) ?? pieces.findLast((piece) => piece.page < page && (piece.kind === 'figure' || piece.runs.length > 0)));
    if (!target) continue;
    // Word hides names that start with an underscore from its list.
    const name = `_Tautan${names.size + 1}`;
    names.set(link.key, name);
    at.set(target, [...(at.get(target) ?? []), name]);
  }
  return { names, at };
}

function isFloating(block: Block): boolean {
  return block.kind === 'figure' && Boolean(block.floating);
}

function isFullPage(block: Block): boolean {
  return block.kind === 'figure' && Boolean(block.fullPage);
}

/** Where a block begins on its page, in the terms Word positions it by. */
function topOf(block: Block): number {
  if (block.kind === 'paragraph') {
    return block.rule ? block.firstBaseline - 1 : block.firstBaseline - WORD_BASELINE * block.lineHeight;
  }
  if (block.kind === 'table') {
    const first = block.rows[0];
    const topBorder = Math.max(0, ...first.cells.map((cell) => cell.borders.top?.width ?? 0));
    return first.top - topBorder / 2;
  }
  return block.rect.y0;
}

