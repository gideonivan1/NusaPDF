/**
 * Links: read from the document's hyperlinks and fields, and written to the
 * PDF as areas of a page that can be clicked.
 */

import { PDFName, PDFString, type PDFDocument, type PDFPage, type PDFRef } from 'pdf-lib';
import type { Turn } from '../geometry';

/** Where a link leads: an address, or a bookmark in the document. */
export interface Link {
  url?: string;
  bookmark?: string;
}

/** Word takes a bookmark's name in capitals and small letters alike. */
export const bookmarkKey = (name: string) => name.toLowerCase();

/**
 * A link to an address as the document has it. Only what a reader may open
 * safely from any computer: scripts are left out, and files, whose paths mean
 * nothing elsewhere and tell of the writer's own computer.
 */
export function linkTo(address: string | undefined, anchor?: string): Link | undefined {
  const target = address?.trim() ?? '';
  const place = anchor?.trim();
  if (target === '' || target.startsWith('#')) {
    const bookmark = place || target.slice(1);
    return bookmark ? { bookmark: bookmarkKey(bookmark) } : undefined;
  }
  const url = /^www\./i.test(target) ? `http://${target}` : target;
  if (!/^(https?|ftp|mailto|tel):/i.test(url)) return undefined;
  const whole = place && !url.includes('#') ? `${url}#${place}` : url;
  // An address in a PDF holds plain letters only.
  return { url: whole.replace(/[\ud800-\udbff][\udc00-\udfff]|[^\x21-\x7e]/g, (letter) => (/^[\ud800-\udfff]$/.test(letter) ? '' : encodeURIComponent(letter))) };
}

/** The link a field makes of its result: HYPERLINK, and references with `\h`. */
export function linkOfField(instruction: string): Link | undefined {
  const words = [...instruction.matchAll(/"((?:[^"\\]|\\.)*)"|(\S+)/g)].map(([, quoted, bare]) => ({
    text: (quoted ?? bare).replace(/\\(["\\])/g, '$1'),
    option: quoted === undefined && bare.startsWith('\\') ? bare.toLowerCase() : undefined,
  }));
  const code = words.shift()?.text.toUpperCase();
  if (code === 'REF' || code === 'PAGEREF' || code === 'NOTEREF') {
    return words.some(({ option }) => option === '\\h') ? linkTo(undefined, words.find(({ option }) => !option)?.text) : undefined;
  }
  if (code !== 'HYPERLINK') return undefined;
  let address: string | undefined;
  let anchor: string | undefined;
  for (let at = 0; at < words.length; at++) {
    const { option, text } = words[at];
    if (option === '\\l') anchor = words[++at]?.text;
    else if (option === '\\o' || option === '\\t') at++;
    else if (!option) address ??= text;
  }
  return linkTo(address, anchor);
}

export const sameLink = (a: Link | undefined, b: Link | undefined) => a?.url === b?.url && a?.bookmark === b?.bookmark;

interface Area {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Gathers the links and the places they lead to while pages are drawn, as those may be on later pages. */
export class PageLinks {
  private readonly areas: { page: PDFPage; rect: number[]; link: Link }[] = [];
  private readonly places = new Map<string, { page: PDFPage; x: number; y: number }>();
  private readonly pdf: PDFDocument;

  constructor(pdf: PDFDocument) {
    this.pdf = pdf;
  }

  /** Marks where a bookmark is. What is drawn again on later pages, such as a table's header, counts where it is first. */
  place(page: PDFPage, name: string, x: number, y: number, turn?: Turn) {
    if (this.places.has(name)) return;
    const [px, py] = turn ? onPage(turn, x, y) : [x, y];
    this.places.set(name, { page, x: px, y: py });
  }

  area(page: PDFPage, { x, y, w, h }: Area, link: Link, turn?: Turn, clip?: { top: number; bottom: number }) {
    const top = Math.max(y, clip?.top ?? -Infinity);
    const bottom = Math.min(y + h, clip?.bottom ?? Infinity);
    if (w <= 0 || bottom - top <= 0.5) return;
    const corners = [[x, top], [x + w, top], [x, bottom], [x + w, bottom]].map(([cx, cy]) => (turn ? onPage(turn, cx, cy) : [cx, cy]));
    const [xs, ys] = [corners.map(([cx]) => cx), corners.map(([, cy]) => cy)];
    const height = page.getHeight();
    this.areas.push({ page, link, rect: [Math.min(...xs), height - Math.max(...ys), Math.max(...xs), height - Math.min(...ys)] });
  }

  /** Writes them. Those to a bookmark the document lacks are left out, as in Word. */
  write() {
    const { context } = this.pdf;
    const [first] = this.pdf.getPages();
    for (const { page, rect, link } of this.areas) {
      let target: Record<string, unknown>;
      if (link.url) target = { A: { Type: 'Action', S: 'URI', URI: PDFString.of(link.url.replace(/[\\()]/g, '\\$&')) } };
      else {
        const place = link.bookmark === '_top' ? { page: first, x: 0, y: 0 } : this.places.get(link.bookmark!);
        if (!place) continue;
        const dest: [PDFRef, PDFName, number, number, null] = [place.page.ref, PDFName.of('XYZ'), Math.max(0, place.x - 3), place.page.getHeight() - Math.max(0, place.y), null];
        target = { Dest: dest };
      }
      // F 4: printed as it is, that is to say not at all, for it has no border.
      page.node.addAnnot(context.register(context.obj({ Type: 'Annot', Subtype: 'Link', Rect: rect, Border: [0, 0, 0], F: 4, ...target } as never)));
    }
  }
}

const onPage = ([a, b, c, d, e, f]: Turn, x: number, y: number) => [a * x + c * y + e, b * x + d * y + f];
