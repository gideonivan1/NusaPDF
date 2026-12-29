/** How far each letter of a font moves the pen, which is where the next one stands. */

import { PDFArray, PDFDict, PDFName, PDFNumber, type PDFObject, PDFRawStream, StandardFontEmbedder, StandardFonts } from 'pdf-lib';
import { CORE, coreOf } from './shapes';
import { contentsOf, name, numberIn, numbersIn } from './streams';
import { isName, operations, type Value } from './tokens';

export interface Glyph {
  /** How many bytes of the string it takes. */
  bytes: number;
  /** For a font at a size of 1: along the line. */
  advance: number;
  /** The part of it that, once covered, makes it unreadable: left, bottom, right, top. */
  core: [number, number, number, number];
  /** The space that word spacing widens. */
  space: boolean;
}

export interface FontReader {
  vertical: boolean;
  /** Whether the widths are its own, and not a guess. */
  sure: boolean;
  read: (text: Uint8Array) => Glyph[];
  /** The bytes that a letter's number stands for in a string; null if it has none. */
  spell: (code: number) => number[] | null;
}

export function fontReader(font: PDFObject | undefined): FontReader {
  if (!(font instanceof PDFDict)) return guess;
  const type = font.lookup(name('Subtype'));
  if (type === name('Type0')) return composite(font);
  if (type === name('Type3')) return drawn(font);
  return simple(font);
}

const oneByOne = (sure: boolean, widthOf: (code: number) => number): FontReader => ({
  vertical: false,
  sure,
  read: (text) => Array.from(text, (code) => ({ bytes: 1, advance: widthOf(code), core: coreOf(widthOf(code)), space: code === 32 })),
  spell: oneByte,
});

const oneByte = (code: number) => (code >= 0 && code < 256 ? [code] : null);

const guess = oneByOne(false, () => 0.5);

function simple(font: PDFDict): FontReader {
  const widths = font.lookup(name('Widths'));
  const descriptor = font.lookup(name('FontDescriptor'));
  if (widths instanceof PDFArray) {
    const list = numbersIn(widths);
    const first = numberIn(font, 'FirstChar') ?? 0;
    const other = descriptor instanceof PDFDict ? (numberIn(descriptor, 'MissingWidth') ?? 0) : 0;
    return oneByOne(true, (code) => (list[code - first] ?? other) / 1000);
  }
  // Only the fonts every reader has may leave their widths out.
  const base = font.lookup(name('BaseFont'));
  const known = base instanceof PDFName ? standard(base.decodeText()) : undefined;
  if (!known || font.lookup(name('Encoding')) instanceof PDFDict) return guess;
  const embedder = StandardFontEmbedder.for(known as never);
  const decoder = new TextDecoder('windows-1252');
  return oneByOne(true, (code) => {
    try {
      return embedder.widthOfTextAtSize(decoder.decode(Uint8Array.of(code)), 1);
    } catch {
      return 0;
    }
  });
}

function standard(base: string): StandardFonts | undefined {
  const plain = base.replace(/^[A-Z]{6}\+/, '');
  const bold = /bold/i.test(plain);
  const italic = /italic|oblique/i.test(plain);
  const pick = (regular: StandardFonts, heavy: StandardFonts, slanted: StandardFonts, both: StandardFonts) => (bold ? (italic ? both : heavy) : italic ? slanted : regular);
  if (/^(Helvetica|Arial)(?!.*(Narrow|Black))/i.test(plain)) return pick(StandardFonts.Helvetica, StandardFonts.HelveticaBold, StandardFonts.HelveticaOblique, StandardFonts.HelveticaBoldOblique);
  if (/^Times/i.test(plain)) return pick(StandardFonts.TimesRoman, StandardFonts.TimesRomanBold, StandardFonts.TimesRomanItalic, StandardFonts.TimesRomanBoldItalic);
  if (/^Courier/i.test(plain)) return pick(StandardFonts.Courier, StandardFonts.CourierBold, StandardFonts.CourierOblique, StandardFonts.CourierBoldOblique);
  return undefined;
}

/** A font whose letters are little drawings, in a measure of its own. */
function drawn(font: PDFDict): FontReader {
  const list = numbersIn(font.lookup(name('Widths')));
  const first = numberIn(font, 'FirstChar') ?? 0;
  const matrix = numbersIn(font.lookup(name('FontMatrix')));
  const [across, up] = matrix.length === 6 ? [matrix[0], matrix[3]] : [0.001, 0.001];
  const box = numbersIn(font.lookup(name('FontBBox')));
  const [low, high] = box.length === 4 && box[1] !== box[3] ? [box[1] * up, box[3] * up] : [0, 0];
  return {
    vertical: false,
    sure: matrix[1] === undefined || (matrix[1] === 0 && matrix[2] === 0),
    read: (text) =>
      Array.from(text, (code) => {
        const width = (list[code - first] ?? 0) * across;
        const core = coreOf(width);
        // Without a box of its own, a letter is taken to be about as high as wide.
        const tall = low === high ? Math.sign(up || 1) * Math.abs(width) : 0;
        const [bottom, top] = tall ? [tall * 0.05, tall * 0.6] : [low + (high - low) * 0.25, low + (high - low) * 0.6];
        return { bytes: 1, advance: width, core: [core[0], Math.min(bottom, top), core[2], Math.max(bottom, top)], space: code === 32 };
      }),
    spell: oneByte,
  };
}

function composite(font: PDFDict): FontReader {
  const descendants = font.lookup(name('DescendantFonts'));
  const inner = descendants instanceof PDFArray ? descendants.lookup(0) : undefined;
  if (!(inner instanceof PDFDict)) return guess;
  const encoding = font.lookup(name('Encoding'));
  const map = codesOf(encoding);
  const vertical = encoding instanceof PDFName ? /(^|-)V$/.test(encoding.decodeText()) : encoding instanceof PDFRawStream && numberIn(encoding.dict, 'WMode') === 1;
  const usual = (numberIn(inner, 'DW') ?? 1000) / 1000;
  const widths = perCode(inner.lookup(name('W')), 1);
  const [fall = 880, drop = -1000] = numbersIn(inner.lookup(name('DW2')));
  const drops = perCode(inner.lookup(name('W2')), 3);
  return {
    vertical,
    sure: map !== null,
    spell: (code) => {
      for (let bytes = 1; map && bytes <= 4; bytes++) {
        const spelled = Array.from({ length: bytes }, (_, index) => Math.floor(code / 256 ** (bytes - 1 - index)) % 256);
        if (code < 256 ** bytes && map(Uint8Array.from(spelled), 0).bytes === bytes) return spelled;
      }
      return null;
    },
    read: (text) => {
      const out: Glyph[] = [];
      for (let i = 0; i < text.length; ) {
        const { bytes, cid } = (map ?? twoBytes)(text, i);
        const width = widths.get(cid)?.[0] ?? usual;
        const space = bytes === 1 && text[i] === 32;
        i += bytes;
        if (vertical) {
          const [advance, right, high] = drops.get(cid) ?? [drop / 1000, width / 2, fall / 1000];
          out.push({ bytes, advance, core: [width * 0.2 - right, CORE.bottom - high, width * 0.8 - right, 0.7 - high], space });
        } else {
          out.push({ bytes, advance: width, core: coreOf(width), space });
        }
      }
      return out;
    },
  };
}

type Codes = (text: Uint8Array, at: number) => { bytes: number; cid: number };
const twoBytes: Codes = (text, at) => ({ bytes: 2, cid: text[at] * 256 + (text[at + 1] ?? 0) });

/** `c [w w w]` and `from to w`, where each may be three numbers instead of one. */
function perCode(object: PDFObject | undefined, each: 1 | 3): Map<number, number[]> {
  const out = new Map<number, number[]>();
  if (!(object instanceof PDFArray)) return out;
  const at = (index: number) => {
    const value = object.lookup(index);
    return value instanceof PDFNumber ? value.asNumber() : 0;
  };
  for (let i = 0; i < object.size(); ) {
    const first = at(i);
    const next = object.lookup(i + 1);
    if (next instanceof PDFArray) {
      const list = numbersIn(next).map((value) => value / 1000);
      for (let j = 0; j * each < list.length; j++) out.set(first + j, list.slice(j * each, (j + 1) * each));
      i += 2;
    } else {
      const values = Array.from({ length: each }, (_, index) => at(i + 2 + index) / 1000);
      for (let code = first; code <= Math.min(at(i + 1), first + 65535); code++) out.set(code, values);
      i += 2 + each;
    }
  }
  return out;
}

/** How the bytes of a string group into characters; null for the tables of East Asian print, which are not carried along. */
function codesOf(encoding: PDFObject | undefined): Codes | null {
  if (encoding instanceof PDFName) return /^Identity-[HV]$/.test(encoding.decodeText()) ? twoBytes : null;
  if (!(encoding instanceof PDFRawStream)) return null;

  const spaces: { bytes: number; low: Uint8Array; high: Uint8Array }[] = [];
  const ranges: { bytes: number; low: number; high: number; cid: number }[] = [];
  const parent = encoding.dict.lookup(name('UseCMap'));
  if (parent && !(parent instanceof PDFName && /^Identity-/.test(parent.decodeText()))) return null;
  const codes = (value: Value | undefined) => (value instanceof Uint8Array ? value : new Uint8Array());
  const whole = (code: Uint8Array) => code.reduce((sum, byte) => sum * 256 + byte, 0);
  for (const { op, args } of operations(contentsOf(encoding))) {
    if (op === 'usecmap' && !args.some((value) => isName(value) && /^Identity-/.test(value.name))) return null;
    if (op === 'endcodespacerange') for (let i = 0; i + 1 < args.length; i += 2) spaces.push({ bytes: codes(args[i]).length, low: codes(args[i]), high: codes(args[i + 1]) });
    if (op === 'endcidrange') for (let i = 0; i + 2 < args.length; i += 3) ranges.push({ bytes: codes(args[i]).length, low: whole(codes(args[i])), high: whole(codes(args[i + 1])), cid: Number(args[i + 2]) });
    if (op === 'endcidchar') for (let i = 0; i + 1 < args.length; i += 2) ranges.push({ bytes: codes(args[i]).length, low: whole(codes(args[i])), high: whole(codes(args[i])), cid: Number(args[i + 1]) });
  }
  if (spaces.length === 0) return null;
  const sizes = [...new Set(spaces.map((space) => space.bytes))].sort();
  return (text, at) => {
    const fits = (bytes: number) => spaces.some((space) => space.bytes === bytes && space.low.every((low, index) => text[at + index] >= low && text[at + index] <= space.high[index]));
    const bytes = sizes.find(fits) ?? sizes[0];
    const code = whole(text.subarray(at, at + bytes));
    const range = ranges.find((one) => one.bytes === bytes && code >= one.low && code <= one.high);
    return { bytes, cid: range ? range.cid + code - range.low : parent ? code : 0 };
  };
}
