/**
 * The links of a PDF, which it keeps apart from its text: areas of a page that
 * lead to an address or to a place in the document. Here they are tied to the
 * letters they lie over, so that Word can have them as links of its own.
 */

import type { PDFDocumentProxy, PDFPageProxy } from 'pdfjs-dist';
import type { Link, PageContent, Rect, TextRun } from '@/lib/pdf/page-content';

interface LinkArea {
  rects: Rect[];
  link: Link;
}

/** The parts of a link annotation used here. pdf.js types them all as `any`. */
interface LinkAnnotation {
  subtype?: string;
  /** Checked by pdf.js: http, https, ftp, mailto or tel. */
  url?: string;
  dest?: string | unknown[] | null;
  rect: number[];
  /** Eight numbers for each line of a link that runs over several. */
  quadPoints?: ArrayLike<number> | null;
}

/** Ties the links of all pages to their text. Those to pages left out are left out too. */
export async function attachLinks(pdf: PDFDocumentProxy, contents: PageContent[]): Promise<void> {
  const byNumber = new Map(contents.map((content) => [content.pageNumber, content]));
  for (const content of contents) {
    const page = await pdf.getPage(content.pageNumber);
    // A damaged link is no reason to go without the document.
    const annotations = (await page.getAnnotations().catch(() => [])) as LinkAnnotation[];
    const areas: LinkArea[] = [];
    for (const annotation of annotations) {
      if (annotation.subtype !== 'Link') continue;
      const link = annotation.url
        ? { key: annotation.url, url: annotation.url }
        : annotation.dest
          ? await placeOf(pdf, annotation.dest, byNumber).catch(() => null)
          : null;
      if (link) areas.push({ rects: rectsOf(annotation, page, content.rotation), link });
    }
    if (areas.length === 0) continue;
    content.links = areas;
    for (const run of content.runs) {
      const spans = areas.flatMap(({ rects, link }) => rects.flatMap((rect) => spanOf(run, rect, link)));
      if (spans.length > 0) run.links = apart(spans);
    }
  }
}

/** Where a destination is: the page, and how far down it. */
async function placeOf(pdf: PDFDocumentProxy, dest: string | unknown[], contents: Map<number, PageContent>): Promise<Link | null> {
  const explicit = typeof dest === 'string' ? await pdf.getDestination(dest) : dest;
  if (!Array.isArray(explicit)) return null;
  const [target, fit, ...values] = explicit as [unknown, { name?: string } | undefined, ...(number | null)[]];
  const index = typeof target === 'number' ? target : await pdf.getPageIndex(target as Parameters<PDFDocumentProxy['getPageIndex']>[0]);
  const content = contents.get(index + 1);
  if (!content) return null;

  const [left, top] =
    fit?.name === 'XYZ' ? [values[0], values[1]] : fit?.name === 'FitH' || fit?.name === 'FitBH' ? [0, values[0]] : fit?.name === 'FitR' ? [values[0], values[3]] : [];
  let y = 0;
  if (typeof top === 'number') {
    const viewport = (await pdf.getPage(index + 1)).getViewport({ scale: 1, rotation: content.rotation });
    y = Math.max(0, viewport.convertToViewportPoint(left ?? 0, top)[1]);
  }
  return { key: `#${index + 1}:${Math.round(y)}`, page: index + 1, y };
}

function rectsOf({ rect, quadPoints }: LinkAnnotation, page: PDFPageProxy, rotation?: number): Rect[] {
  const viewport = page.getViewport({ scale: 1, rotation });
  const boxOf = (xs: number[], ys: number[]): Rect => {
    const [ax, ay] = viewport.convertToViewportPoint(Math.min(...xs), Math.min(...ys));
    const [bx, by] = viewport.convertToViewportPoint(Math.max(...xs), Math.max(...ys));
    return { x0: Math.min(ax, bx), y0: Math.min(ay, by), x1: Math.max(ax, bx), y1: Math.max(ay, by) };
  };
  const quads = Array.from(quadPoints ?? []);
  if (quads.length < 8) return [boxOf([rect[0], rect[2]], [rect[1], rect[3]])];
  const out: Rect[] = [];
  for (let at = 0; at + 8 <= quads.length; at += 8) {
    const quad = quads.slice(at, at + 8);
    out.push(boxOf(quad.filter((_, index) => index % 2 === 0), quad.filter((_, index) => index % 2 === 1)));
  }
  return out;
}

/** About how wide letters are among each other, to tell which of them a link starts and ends at. */
const breadth = (letter: string) => (/[iljtfrI.,:;'!|()[\]\s]/.test(letter) ? 0.55 : /[mwMW@%]/.test(letter) ? 1.5 : /[A-Z]/.test(letter) ? 1.25 : 1);

/** Which letters of a run a link lies over. */
function spanOf(run: TextRun, rect: Rect, link: Link): NonNullable<TextRun['links']> {
  const middle = run.baseline - 0.3 * run.size;
  if (middle < rect.y0 || middle > rect.y1) return [];
  const length = run.text.length;
  const slack = 0.35 * run.size;
  if (Math.min(run.x1, rect.x1) - Math.max(run.x0, rect.x0) < Math.min(slack, 0.5 * (run.x1 - run.x0))) return [];
  if (rect.x0 <= run.x0 + slack && rect.x1 >= run.x1 - slack) return [{ start: 0, end: length, link }];

  const ends = [0];
  for (const letter of run.text.split('')) ends.push(ends[ends.length - 1] + breadth(letter));
  const scale = (run.x1 - run.x0) / ends[length];
  /** The letter boundary at `x`, or the edge of a word right by it: links hardly ever start within one. */
  const boundary = (x: number) => {
    const distance = (at: number) => Math.abs(run.x0 + ends[at] * scale - x);
    const all = ends.map((_, at) => at);
    const nearest = (among: number[]) => among.reduce((best, at) => (distance(at) < distance(best) ? at : best));
    const edges = all.filter((at) => at === 0 || at === length || /[\p{L}\p{N}]/u.test(run.text[at - 1]) !== /[\p{L}\p{N}]/u.test(run.text[at]));
    const edge = nearest(edges);
    return distance(edge) <= Math.max(1.2 * run.size, 0.04 * (run.x1 - run.x0)) ? edge : nearest(all);
  };
  let start = rect.x0 <= run.x0 + slack ? 0 : boundary(rect.x0);
  let end = rect.x1 >= run.x1 - slack ? length : boundary(rect.x1);
  while (start < end && /\s/.test(run.text[start])) start++;
  while (end > start && /\s/.test(run.text[end - 1])) end--;
  return end > start ? [{ start, end, link }] : [];
}

/** In order, and none over another. */
function apart(spans: NonNullable<TextRun['links']>): NonNullable<TextRun['links']> {
  const out: typeof spans = [];
  for (const span of [...spans].sort((a, b) => a.start - b.start)) {
    const start = Math.max(span.start, out[out.length - 1]?.end ?? 0);
    if (span.end > start) out.push({ ...span, start });
  }
  return out;
}

/** The text of a run in pieces, each with the link it is part of. */
export function linkedPieces(run: TextRun, text: string): { text: string; link?: Link }[] {
  if (!run.links || text.length !== run.text.length) return [{ text }];
  const out: { text: string; link?: Link }[] = [];
  let at = 0;
  for (const { start, end, link } of run.links) {
    if (start > at) out.push({ text: text.slice(at, start) });
    out.push({ text: text.slice(start, end), link });
    at = end;
  }
  if (at < text.length) out.push({ text: text.slice(at) });
  return out;
}

/** The link that lies over most of a picture. */
export function linkOver(rect: Rect, areas: LinkArea[] = []): Link | undefined {
  const size = (rect.x1 - rect.x0) * (rect.y1 - rect.y0);
  return areas.find(({ rects }) =>
    rects.some((area) => {
      const across = Math.min(rect.x1, area.x1) - Math.max(rect.x0, area.x0);
      const down = Math.min(rect.y1, area.y1) - Math.max(rect.y0, area.y0);
      return across > 0 && down > 0 && across * down >= 0.6 * size;
    }),
  )?.link;
}
