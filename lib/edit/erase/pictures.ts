/** Painting over part of a picture, in its own pixels. */

import { PDFArray, type PDFContext, PDFDict, PDFName, type PDFObject, PDFRawStream } from 'pdf-lib';
import { apply, type Dot, inverse, type Matrix, type Rect } from './shapes';
import { name, numberIn, numbersIn, repacked, unpack } from './streams';
import { Unreadable } from './tokens';

export interface Area extends Rect {
  /** What covers it, as #rrggbb. */
  color: string;
}

/** For each row of pixels that an area reaches: the first pixel, and the one after the last. */
type Rows = Map<number, [number, number]>;

/** `place` takes the picture, one wide and one high, to the page. */
export function pictureWithout(context: PDFContext, picture: PDFRawStream, place: Matrix, areas: Area[]): PDFRawStream {
  const { dict } = picture;
  const [width, height] = [numberIn(dict, 'Width', 'W') ?? 0, numberIn(dict, 'Height', 'H') ?? 0];
  if (!(width > 0 && height > 0)) throw new Unreadable('ukuran gambar');
  const stencil = dict.lookup(name('ImageMask'))?.toString() === 'true';
  const reached = areas.map((area) => ({ rows: rowsOf(area, place, width, height), color: area.color }));

  const { data, still } = unpack(picture);
  if (still) throw new Unreadable(still);
  const depth = stencil ? 1 : (numberIn(dict, 'BitsPerComponent', 'BPC') ?? 8);
  const space = stencil ? { parts: 1, plain: false } : spaceOf(dict.lookup(name('ColorSpace')));
  const own = data.slice();
  for (const { rows, color } of reached) {
    // A stencil paints where its bit is 0, unless it says otherwise.
    const blank = stencil ? [numbersIn(dict.lookup(name('Decode')))[0] === 1 ? 0 : 1] : space.plain && !dict.has(name('Decode')) ? partsOf(color, space.parts) : Array.from({ length: space.parts }, () => 0);
    fill(own, width, depth, rows, blank);
  }
  const out = repacked(context, dict, own);
  withMasks(context, dict, out, place, areas);
  return out;
}

/** The see-through part is a picture of its own, and has the shape of what was erased. */
function withMasks(context: PDFContext, from: PDFDict, to: PDFRawStream, place: Matrix, areas: Area[]): void {
  for (const key of ['SMask', 'Mask']) {
    const mask = from.lookup(name(key));
    if (!(mask instanceof PDFRawStream)) continue;
    // In a mask, black is what does not show.
    const clear = areas.map((area) => ({ ...area, color: '#000000' }));
    to.dict.set(name(key), context.register(pictureWithout(context, mask, place, clear)));
  }
}

/** A JPEG goes by way of a canvas, as nothing else here can read one. */
export async function photoWithout(context: PDFContext, picture: PDFRawStream, place: Matrix, areas: Area[]): Promise<PDFRawStream> {
  const { dict } = picture;
  const { data, still } = unpack(picture);
  if (still !== 'DCTDecode') return pictureWithout(context, picture, place, areas);
  const mask = dict.lookup(name('SMask'));
  if (mask instanceof PDFRawStream && unpack(mask).still) {
    // Its mask is a JPEG too, which must stay one shade to a pixel.
    const plain = await grayOf(context, mask);
    dict.context.assign(dict.get(name('SMask')) as never, plain);
  }
  const { parts, plain } = spaceOf(dict.lookup(name('ColorSpace')) ?? name('DeviceRGB'));
  if (!plain || parts === 4 || dict.has(name('Decode')) || dict.lookup(name('Mask')) instanceof PDFArray) throw new Unreadable('warna JPEG');
  const [width, height] = [numberIn(dict, 'Width') ?? 0, numberIn(dict, 'Height') ?? 0];
  const { canvas, brush } = await opened(data, width, height);
  for (const area of areas) {
    brush.fillStyle = area.color;
    for (const [y, [from, to]] of rowsOf(area, place, width, height)) brush.fillRect(from, y, to - from, 1);
  }
  const blob = await canvas.convertToBlob({ type: 'image/jpeg', quality: 0.92 });
  const out = repacked(context, dict, new Uint8Array(await blob.arrayBuffer()), 'DCTDecode');
  out.dict.set(name('ColorSpace'), name('DeviceRGB'));
  out.dict.set(name('BitsPerComponent'), context.obj(8));
  withMasks(context, dict, out, place, areas);
  return out;
}

async function grayOf(context: PDFContext, picture: PDFRawStream): Promise<PDFRawStream> {
  const { data, still } = unpack(picture);
  if (still !== 'DCTDecode') throw new Unreadable(String(still));
  const [width, height] = [numberIn(picture.dict, 'Width') ?? 0, numberIn(picture.dict, 'Height') ?? 0];
  const { brush } = await opened(data, width, height);
  const pixels = brush.getImageData(0, 0, width, height).data;
  return repacked(context, picture.dict, Uint8Array.from({ length: width * height }, (_, index) => pixels[index * 4]));
}

async function opened(data: Uint8Array, width: number, height: number) {
  // The way up that a camera noted is not for a PDF to heed, nor is its colour profile.
  const bitmap = await createImageBitmap(new Blob([data as BlobPart], { type: 'image/jpeg' }), { imageOrientation: 'none', colorSpaceConversion: 'none' });
  if (bitmap.width !== width || bitmap.height !== height) throw new Unreadable('ukuran JPEG');
  const canvas = new OffscreenCanvas(width, height);
  const brush = canvas.getContext('2d', { alpha: false });
  if (!brush) throw new Unreadable('kanvas');
  brush.drawImage(bitmap, 0, 0);
  bitmap.close();
  return { canvas, brush };
}

/** How many numbers make a colour, and whether they are simply shades of light. */
function spaceOf(space: PDFObject | undefined): { parts: number; plain: boolean } {
  const kind = space instanceof PDFArray ? space.lookup(0) : space;
  if (!(kind instanceof PDFName)) throw new Unreadable('ruang warna');
  switch (kind.decodeText()) {
    case 'DeviceGray':
    case 'CalGray':
    case 'G':
      return { parts: 1, plain: true };
    case 'DeviceRGB':
    case 'CalRGB':
    case 'RGB':
      return { parts: 3, plain: true };
    case 'Lab':
      return { parts: 3, plain: false };
    case 'DeviceCMYK':
    case 'CMYK':
      return { parts: 4, plain: true };
    case 'Indexed':
    case 'I':
    case 'Separation':
      return { parts: 1, plain: false };
    case 'DeviceN': {
      const names = (space as PDFArray).lookup(1);
      return { parts: names instanceof PDFArray ? names.size() : 1, plain: false };
    }
    case 'ICCBased': {
      const profile = (space as PDFArray).lookup(1);
      const parts = profile instanceof PDFRawStream ? numberIn(profile.dict, 'N') : undefined;
      if (parts !== 1 && parts !== 3 && parts !== 4) throw new Unreadable('profil warna');
      return { parts, plain: true };
    }
    default:
      throw new Unreadable('ruang warna');
  }
}

/** A colour as shares of 1, in as many parts as the picture has. */
function partsOf(color: string, parts: number): number[] {
  const value = parseInt(color.slice(1), 16);
  const rgb = [(value >> 16) & 255, (value >> 8) & 255, value & 255].map((part) => part / 255);
  const gray = 0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2];
  return parts === 3 ? rgb : parts === 1 ? [gray] : [0, 0, 0, 1 - gray];
}

function fill(data: Uint8Array, width: number, depth: number, rows: Rows, blank: number[]): void {
  const parts = blank.length;
  const most = 2 ** depth - 1;
  const row = Math.ceil((width * parts * depth) / 8);
  const values = blank.map((share) => Math.round(share * most));
  for (const [y, [from, to]] of rows) {
    for (let x = from; x < to; x++) {
      for (let part = 0; part < parts; part++) {
        const bit = (x * parts + part) * depth;
        const at = y * row + (bit >> 3);
        if (at >= data.length) return;
        if (depth === 8) data[at] = values[part];
        else if (depth === 16) {
          data[at] = values[part] >> 8;
          data[at + 1] = values[part] & 255;
        } else {
          const shift = 8 - depth - (bit & 7);
          data[at] = (data[at] & ~(most << shift)) | (values[part] << shift);
        }
      }
    }
  }
}

/** Every pixel that the area reaches, even by a sliver. */
function rowsOf(area: Rect, place: Matrix, width: number, height: number): Rows {
  // Pixels count from the top left, a picture's own square from the bottom left.
  const back = inverse(place);
  const rows: Rows = new Map();
  if (!back) return rows;
  const quad = ([[area.x0, area.y0], [area.x1, area.y0], [area.x1, area.y1], [area.x0, area.y1]] as Dot[]).map((dot) => {
    const [u, v] = apply(back, dot);
    return [u * width, (1 - v) * height] as Dot;
  });
  const ys = quad.map(([, y]) => y);
  const slack = 1e-4;
  const last = Math.min(height, Math.ceil(Math.max(...ys) - slack));
  for (let y = Math.max(0, Math.floor(Math.min(...ys) + slack)); y < last; y++) {
    const xs: number[] = [];
    for (const [index, [ax, ay]] of quad.entries()) {
      const [bx, by] = quad[(index + 1) % 4];
      if (ay >= y && ay <= y + 1) xs.push(ax);
      for (const edge of [y, y + 1]) if (ay < edge !== by < edge) xs.push(ax + ((edge - ay) / (by - ay)) * (bx - ax));
    }
    if (xs.length === 0) continue;
    const from = Math.max(0, Math.floor(Math.min(...xs) + slack));
    const to = Math.min(width, Math.ceil(Math.max(...xs) - slack));
    if (from < to) rows.set(y, [from, to]);
  }
  return rows;
}
