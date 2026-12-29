/** Unpacking and packing what a PDF holds in its streams. */

import { decodePDFRawStream, PDFArray, type PDFContext, PDFDict, PDFName, PDFNumber, type PDFObject, PDFRawStream } from 'pdf-lib';
import { Unreadable } from './tokens';

export const name = (text: string) => PDFName.of(text);

export function numberIn(dict: PDFDict, ...keys: string[]): number | undefined {
  for (const key of keys) {
    const value = dict.lookup(name(key));
    if (value instanceof PDFNumber) return value.asNumber();
  }
  return undefined;
}

export function numbersIn(object: PDFObject | undefined): number[] {
  return object instanceof PDFArray ? Array.from({ length: object.size() }, (_, index) => object.lookup(index)).map((value) => (value instanceof PDFNumber ? value.asNumber() : 0)) : [];
}

/** The filters whose result is a picture, which only a picture decoder reads. */
const PICTURES = ['DCTDecode', 'JPXDecode', 'JBIG2Decode', 'CCITTFaxDecode'];

/** The data as far as it can be unpacked, and the picture format it is still in. */
export function unpack(stream: PDFRawStream): { data: Uint8Array; still: string | null } {
  const { dict } = stream;
  const filters = listOf(dict.lookup(name('Filter')));
  const params = listOf(dict.lookup(name('DecodeParms')));
  let data = stream.contents;
  for (const [index, filter] of filters.entries()) {
    if (!(filter instanceof PDFName)) throw new Unreadable('filter');
    const kind = filter.decodeText();
    if (PICTURES.includes(kind)) {
      if (index < filters.length - 1) throw new Unreadable('filter sesudah gambar');
      return { data, still: kind };
    }
    const parms = params[index] instanceof PDFDict ? (params[index] as PDFDict) : undefined;
    const one = PDFDict.withContext(dict.context);
    one.set(name('Filter'), filter);
    if (parms) one.set(name('DecodeParms'), parms);
    // pdf-lib knows the packing but not the predictors that may lie under it.
    data = unpredict(decodePDFRawStream(PDFRawStream.of(one, data)).decode(), parms);
  }
  return { data, still: null };
}

/** Of a stream that holds no picture. */
export function contentsOf(stream: PDFObject | undefined): Uint8Array {
  if (!(stream instanceof PDFRawStream)) return new Uint8Array();
  const { data, still } = unpack(stream);
  if (still) throw new Unreadable(still);
  return data;
}

function listOf(object: PDFObject | undefined): (PDFObject | undefined)[] {
  if (object instanceof PDFArray) return Array.from({ length: object.size() }, (_, index) => object.lookup(index));
  return object ? [object] : [];
}

function unpredict(data: Uint8Array, parms?: PDFDict): Uint8Array {
  const predictor = parms ? (numberIn(parms, 'Predictor') ?? 1) : 1;
  if (!parms || predictor <= 1) return data;
  const colors = numberIn(parms, 'Colors') ?? 1;
  const depth = numberIn(parms, 'BitsPerComponent') ?? 8;
  const row = Math.ceil(((numberIn(parms, 'Columns') ?? 1) * colors * depth) / 8);
  const step = Math.max(1, (colors * depth) >> 3);
  if (predictor === 2) {
    if (depth !== 8) throw new Unreadable('prediktor TIFF');
    const out = data.slice();
    for (let i = 0; i < out.length; i++) if (i % row >= step) out[i] += out[i - step];
    return out;
  }
  const rows = Math.ceil(data.length / (row + 1));
  const out = new Uint8Array(rows * row);
  for (let y = 0; y < rows; y++) {
    const kind = data[y * (row + 1)];
    for (let x = 0; x < row; x++) {
      const at = y * row + x;
      const raw = data[y * (row + 1) + 1 + x] ?? 0;
      const left = x >= step ? out[at - step] : 0;
      const up = y > 0 ? out[at - row] : 0;
      const corner = y > 0 && x >= step ? out[at - row - step] : 0;
      out[at] = raw + (kind === 1 ? left : kind === 2 ? up : kind === 3 ? (left + up) >> 1 : kind === 4 ? paeth(left, up, corner) : 0);
    }
  }
  return out;
}

function paeth(left: number, up: number, corner: number): number {
  const guess = left + up - corner;
  const [a, b, c] = [Math.abs(guess - left), Math.abs(guess - up), Math.abs(guess - corner)];
  return a <= b && a <= c ? left : b <= c ? up : corner;
}

/** A stream with the same settings and other data. */
export function repacked(context: PDFContext, dict: PDFDict, data: Uint8Array, filter: 'FlateDecode' | 'DCTDecode' = 'FlateDecode'): PDFRawStream {
  const own = dict.clone(context);
  // Private data of the program that made it may hold all of it once more.
  for (const key of ['DecodeParms', 'DL', 'F', 'FFilter', 'FDecodeParms', 'Metadata', 'PieceInfo', 'OPI', 'Alternates', 'LastModified']) own.delete(name(key));
  own.set(name('Filter'), name(filter));
  const packed = filter === 'FlateDecode' ? (context.flateStream(data) as PDFRawStream).contents : data;
  own.set(name('Length'), PDFNumber.of(packed.length));
  return PDFRawStream.of(own, packed);
}
