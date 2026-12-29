'use client';

import type { PDFDocumentProxy } from 'pdfjs-dist';
import { NusaError } from '@/lib/errors';
import { erasePdf } from '@/lib/pdf/client';
import { pictureOfPage, withDocument } from '@/lib/pdf/render';
import { areaOf, type ErasedPage } from './areas';
import { lettersOf } from '../letters';
import { isClean, wordsIn } from './leftovers';

/**
 * Takes what lies in the areas out of the file, and does not take the engine's
 * word for it: another reader looks through the result. A page that cannot be
 * done for certain is replaced by a picture of itself.
 */
export async function eraseContent(
  /** The same as in `file`, opened. */
  doc: PDFDocumentProxy,
  OPS: Record<string, number>,
  file: Uint8Array,
  pages: ErasedPage[],
  onProgress: (done: number, total: number, label: string) => void,
): Promise<{ bytes: Uint8Array; pictured: number[] }> {
  const before = new Map<number, Awaited<ReturnType<typeof lettersOf>>>();
  for (const [done, { index }] of pages.entries()) {
    onProgress(done, pages.length, 'Membaca halaman…');
    before.set(index, await lettersOf(await doc.getPage(index + 1), OPS));
  }
  const areasOf = new Map(pages.map(({ index, geometry, areas }) => [index, areas.map((area) => areaOf(area, geometry))]));
  const words = pages.flatMap(({ index }) => wordsIn(before.get(index)!, areasOf.get(index)!));

  const pictures: Record<number, Uint8Array> = {};
  // At most: the engine gives up on some pages, then the check on some others.
  for (let round = 0; round < 3; round++) {
    const { bytes, failed } = await erasePdf(file.slice().buffer, pages, pictures, words, (done, total) => onProgress(done, total, 'Menghapus isi…'));
    const left = bytes
      ? await withDocument(bytes, async (made) => {
          const wrong: number[] = [];
          for (const [done, { index }] of pages.entries()) {
            onProgress(done, pages.length, 'Memeriksa hasil…');
            const after = await lettersOf(await made.getPage(index + 1), OPS);
            if (pictures[index] ? after.length > 0 : !isClean(before.get(index)!, after, areasOf.get(index)!)) wrong.push(index);
          }
          return wrong;
        })
      : failed;
    if (bytes && left.length === 0) return { bytes, pictured: Object.keys(pictures).map(Number) };
    for (const index of left) {
      if (pictures[index]) throw new NusaError('E_UNKNOWN', `Isi halaman ${index + 1} tidak dapat dihapus`);
      pictures[index] = await pictureOfPage(doc, index + 1, areasOf.get(index)!);
    }
  }
  throw new NusaError('E_UNKNOWN', 'Isi tidak dapat dihapus');
}
