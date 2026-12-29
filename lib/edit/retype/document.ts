/**
 * Takes lines out of a PDF and sets others in their place, in the fonts the
 * document has. Runs in the engine's worker.
 */

import { type PDFDocument, type PDFFont, PDFRef } from 'pdf-lib';
import { contentWithout, type Eraser, Names, short, type Wanted } from '../erase/content';
import { collect, pageContents, withoutStructure } from '../erase/document';
import { name } from '../erase/streams';
import { bytesOf, latin } from '../erase/tokens';
import type { Piece, RetypedPage } from './pieces';

const eraserFor = (pdf: PDFDocument, letters: Wanted[]): Eraser => ({ context: pdf.context, areas: [], tags: [], hurt: new Set(), count: 0, letters });

/** Which letters of a page can be taken out, one by one. */
export async function lettersWithin(pdf: PDFDocument, index: number, letters: RetypedPage['take']): Promise<boolean[]> {
  const page = pdf.getPage(index);
  const wanted = letters.map((letter): Wanted => ({ ...letter, found: null }));
  await contentWithout(pageContents(page), new Names(pdf.context, page.node.Resources()), { ...eraserFor(pdf, wanted), looking: true });
  return wanted.map(({ found }) => found !== null);
}

export async function retypeLines(pdf: PDFDocument, pages: RetypedPage[], files: Record<string, Uint8Array>, onProgress?: (done: number, total: number) => void): Promise<void> {
  const { context } = pdf;
  const fonts = new Map<string, { font: PDFFont; known: Set<number> }>();
  const hurt = new Map<PDFRef, Set<number>>();

  for (const [done, { index, take, pieces }] of pages.entries()) {
    const page = pdf.getPage(index);
    const wanted = take.map((letter): Wanted => ({ ...letter, found: null }));
    const eraser = eraserFor(pdf, wanted);
    const names = new Names(context, page.node.Resources());
    const changed = await contentWithout(pageContents(page), names, eraser);
    if (!changed || wanted.some(({ found }) => !found)) throw new Error(`halaman ${index + 1}: tidak semua huruf ditemukan`);

    const listed = new Map<PDFRef | object, string>();
    const nameOf = (font: Parameters<Names['add']>[1]) => {
      let own = listed.get(font);
      if (!own) listed.set(font, (own = names.add('Font', font)));
      return own;
    };
    const out: string[] = [];
    for (const piece of pieces) {
      const { fill, stroke, font, reader } = wanted[piece.letter].found!;
      let key: string;
      let spell: (item: Exclude<Piece['items'][number], number>) => string;
      if (piece.file) {
        const own = await fontFrom(pdf, fonts, piece.file, files);
        key = nameOf(own.font.ref);
        spell = (item) => ('text' in item && own.known.has(item.text.codePointAt(0)!) ? own.font.encodeText(item.text).toString() : '');
      } else {
        key = nameOf(font);
        spell = (item) => {
          const bytes = 'code' in item ? reader.spell(item.code) : null;
          if (!bytes) throw new Error(`halaman ${index + 1}: huruf tanpa kode`);
          return `<${bytes.map((byte) => byte.toString(16).padStart(2, '0')).join('')}>`;
        };
      }

      const [a, b, c, d, e, f] = piece.matrix;
      const size = Math.hypot(c, d);
      const { alpha, mode } = piece;
      const see = alpha < 1 ? `/${names.add('ExtGState', context.obj({ Type: 'ExtGState', ca: alpha, CA: alpha }))} gs ` : '';
      const lines = mode === 0 ? '' : `${stroke ?? ink(piece.stroke ?? piece.color, 'RG')} ${short(piece.strokeWidth, 4)} w `;
      const items = piece.items.map((item) => (typeof item === 'number' ? short(item, 2) : spell(item))).join(' ');
      out.push(`q ${see}${fill ?? ink(piece.color, 'rg')} ${lines}BT /${key} ${short(size, 4)} Tf ${mode} Tr ${[a / size, b / size, c / size, d / size].map((value) => short(value, 6)).join(' ')} ${short(e, 4)} ${short(f, 4)} Tm [${items}] TJ ET Q`);
    }

    page.node.set(name('Contents'), context.register(context.flateStream(bytesOf(`q\n${latin(changed)}\nQ\n${out.join('\n')}\n`))));
    page.node.set(name('Resources'), names.dict);
    // Small pictures of the page still show the old words.
    for (const key of ['Thumb', 'PieceInfo']) page.node.delete(name(key));
    hurt.set(page.ref, eraser.hurt);
    onProgress?.(done + 1, pages.length);
  }

  withoutStructure(pdf, hurt, new Set());
  await pdf.flush();
  collect(context);
}

async function fontFrom(pdf: PDFDocument, fonts: Map<string, { font: PDFFont; known: Set<number> }>, file: string, files: Record<string, Uint8Array>) {
  let own = fonts.get(file);
  if (!own) {
    if (fonts.size === 0) pdf.registerFontkit((await import('@pdf-lib/fontkit')).default as never);
    const font = await pdf.embedFont(files[file], {
      // pdf-lib's subsetter loses the accented letters of Carlito.
      subset: !file.startsWith('Carlito'),
      features: { liga: false, clig: false, calt: false, dlig: false, kern: false },
    });
    fonts.set(file, (own = { font, known: new Set(font.getCharacterSet()) }));
  }
  return own;
}

function ink(hex: string, operator: 'rg' | 'RG'): string {
  const value = parseInt(hex.slice(1), 16);
  return `${[value >> 16, (value >> 8) & 255, value & 255].map((part) => short((part & 255) / 255, 4)).join(' ')} ${operator}`;
}
