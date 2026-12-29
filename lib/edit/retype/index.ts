'use client';

import { lettersMissing, loadFont, metricsOf } from '@/lib/edit/fonts';
import type { PageGeometry } from '@/lib/edit/geometry';
import { fontOf, lettersOf, type PdfjsFont } from '@/lib/edit/letters';
import type { RetypeMark } from '@/lib/edit/marks';
import { NusaError } from '@/lib/errors';
import { findLetters, retypePdf } from '@/lib/pdf/client';
import { getLoadedDocument, withDocument } from '@/lib/pdf/render';
import { isRetyped } from './check';
import { compose } from './compose';
import { type DocumentFonts, learn } from './fonts';
import { linesOf, type TextLine } from './lines';
import { retypedPage } from './pieces';

/** The fonts of the open document, which know more letters with every page that is read. */
let known: { document: string; fonts: DocumentFonts; read: Set<number> } | null = null;

async function readPage(document: string, index: number) {
  const { doc, OPS } = await getLoadedDocument(document);
  if (known?.document !== document) known = { document, fonts: {}, read: new Set() };
  const { fonts, read } = known;
  const page = await doc.getPage(index + 1);
  const letters = await lettersOf(page, OPS);
  const infos = new Map<string, PdfjsFont>();
  for (const id of new Set(letters.map(({ fontId }) => fontId))) infos.set(id, await fontOf(page, id));
  learn(fonts, letters, (id) => infos.get(id));
  read.add(index);
  return { page, letters, fonts };
}

/** The lines of a page that can be changed. */
export async function linesOfPage(document: string, file: File, index: number, geometry: PageGeometry): Promise<TextLine[]> {
  const { letters, fonts } = await readPage(document, index);
  const lines = linesOf(letters, geometry, fonts);
  if (lines.length === 0) return [];
  const found = await findLetters(document, file, index, lines.flatMap((line) => line.letters));
  let at = 0;
  return lines.filter((line) => {
    const own = found.slice(at, (at += line.letters.length));
    return own.length > 0 && own.every(Boolean);
  });
}

/** How many more pages to look through for a letter. */
const FURTHER = 60;

/** Looks for letters a font has not been seen to have yet on the pages around. */
export async function seekLetters(document: string, from: number, wanted: { font: string; letters: string[] }[], signal: AbortSignal): Promise<void> {
  const { doc } = await getLoadedDocument(document);
  const complete = () => wanted.every(({ font, letters }) => letters.every((letter) => known?.fonts[font]?.letters.has(letter)));
  for (let away = 1, left = FURTHER; left > 0 && away < doc.numPages; away++) {
    for (const index of [from + away, from - away]) {
      if (index < 0 || index >= doc.numPages || (known?.document === document && known.read.has(index))) continue;
      if (signal.aborted || complete()) return;
      const { page } = await readPage(document, index);
      page.cleanup();
      left--;
    }
  }
}

export interface PageOfLines {
  index: number;
  geometry: PageGeometry;
  marks: RetypeMark[];
}

/** Puts the new words into the file, and has another reader look whether they and all the rest are there. */
export async function retypeContent(document: string, file: Uint8Array, pages: PageOfLines[], onProgress: (done: number, total: number, label: string) => void): Promise<Uint8Array> {
  const files = new Map<string, Uint8Array>();
  const lost = new Map<string, Set<string>>();
  for (const { marks } of pages) {
    for (const { line, text, hold } of marks) {
      for (const { file: name, text: letter } of compose(line, text, hold, metricsOf).glyphs) {
        if (!name) continue;
        if (!files.has(name)) files.set(name, (await loadFont(name)).data);
        if (!lost.has(letter)) lost.set(letter, new Set((await lettersMissing(letter, name)).length > 0 ? [name] : []));
      }
    }
  }

  // Now that the fonts are there, every letter is where it will be drawn.
  const made = pages.map(({ index, geometry, marks }) => retypedPage(index, marks, geometry, metricsOf));
  const bytes = await retypePdf(file.slice().buffer, made.map(({ page }) => page), Object.fromEntries(files), (done, total) => onProgress(done, total, 'Mengubah teks…'));
  const { doc, OPS } = await getLoadedDocument(document);
  await withDocument(bytes, async (result) => {
    for (const [done, { page, expected }] of made.entries()) {
      onProgress(done, made.length, 'Memeriksa hasil…');
      const before = await lettersOf(await doc.getPage(page.index + 1), OPS);
      const after = await lettersOf(await result.getPage(page.index + 1), OPS);
      const readable = expected.filter(({ text }) => !lost.get(text)?.size);
      if (!isRetyped(before, after, page.take, readable)) throw new NusaError('E_RETYPE', `Baris di halaman ${page.index + 1} tidak dapat diubah`);
    }
  });
  return bytes;
}
