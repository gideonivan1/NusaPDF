/** Reads the drawing instructions of a page, and where in the bytes each one stands. */

export interface Name {
  name: string;
}
export interface Dict {
  entries: { key: string; value: Value; from: number; to: number }[];
}
export type Value = number | boolean | null | Name | Uint8Array | Dict | Value[];

export interface Op {
  op: string;
  args: Value[];
  /** From its first operand to the end of the operator. */
  from: number;
  to: number;
  /** Of an inline picture, which reads as one `BI`. */
  image?: { dict: Dict; data: Uint8Array };
}

export const isName = (value: Value | undefined): value is Name => typeof value === 'object' && value !== null && 'name' in value;
export const isDict = (value: Value | undefined): value is Dict => typeof value === 'object' && value !== null && 'entries' in value && Array.isArray(value.entries);
export const numbers = (values: Value[]): number[] => values.filter((value) => typeof value === 'number');

const BLANK = new Set([0, 9, 10, 12, 13, 32]);
const DELIMITER = new Set([...'()<>[]{}/%'].map((letter) => letter.charCodeAt(0)));
const regular = (code: number | undefined) => code !== undefined && !BLANK.has(code) && !DELIMITER.has(code);
const hex = (code: number) => (code >= 48 && code <= 57 ? code - 48 : (code | 32) >= 97 && (code | 32) <= 102 ? (code | 32) - 87 : -1);

/** Thrown at what cannot be read for certain. */
export class Unreadable extends Error {}

export function* operations(bytes: Uint8Array): Generator<Op> {
  let i = 0;

  const skip = () => {
    for (;;) {
      while (i < bytes.length && BLANK.has(bytes[i])) i++;
      if (bytes[i] !== 37 /* % */) return;
      while (i < bytes.length && bytes[i] !== 10 && bytes[i] !== 13) i++;
    }
  };

  const word = () => {
    const from = i;
    while (regular(bytes[i])) i++;
    return latin(bytes.subarray(from, i));
  };

  const literal = () => {
    const out: number[] = [];
    let open = 1;
    i++;
    for (; i < bytes.length; i++) {
      let code = bytes[i];
      if (code === 40) open++;
      else if (code === 41 && --open === 0) break;
      else if (code === 92 /* \ */) {
        code = bytes[++i];
        if (code === 13 || code === 10) {
          if (code === 13 && bytes[i + 1] === 10) i++;
          continue;
        }
        if (code >= 48 && code <= 55) {
          let value = 0;
          for (let digits = 0; digits < 3 && bytes[i] >= 48 && bytes[i] <= 55; digits++) value = value * 8 + bytes[i++] - 48;
          i--;
          out.push(value & 255);
          continue;
        }
        const escaped = 'nrtbf'.indexOf(String.fromCharCode(code));
        out.push(escaped < 0 ? code : [10, 13, 9, 8, 12][escaped]);
        continue;
      }
      out.push(code);
    }
    i++;
    return Uint8Array.from(out);
  };

  const hexadecimal = () => {
    const digits: number[] = [];
    i++;
    for (; i < bytes.length && bytes[i] !== 62; i++) if (hex(bytes[i]) >= 0) digits.push(hex(bytes[i]));
    i++;
    if (digits.length % 2) digits.push(0);
    return Uint8Array.from({ length: digits.length / 2 }, (_, at) => digits[at * 2] * 16 + digits[at * 2 + 1]);
  };

  /** Entries up to `>>`, or in an inline picture up to `ID`. */
  const entries = (inline = false): Dict => {
    const out: Dict['entries'] = [];
    for (;;) {
      skip();
      if (i >= bytes.length) throw new Unreadable('kamus terputus');
      if (!inline && bytes[i] === 62) {
        i += 2;
        return { entries: out };
      }
      const from = i;
      const key = next();
      if (inline && key === 'ID') return { entries: out };
      if (typeof key === 'string' || !isName(key)) throw new Unreadable('kunci kamus');
      skip();
      const value = next();
      if (typeof value === 'string') throw new Unreadable('nilai kamus');
      out.push({ key: key.name, value, from, to: i });
    }
  };

  /** A value, or an operator as a bare string. */
  const next = (): Value | string => {
    const code = bytes[i];
    if (code === 47 /* / */) {
      i++;
      return { name: word().replace(/#([\da-f]{2})/gi, (_, pair) => String.fromCharCode(parseInt(pair, 16))) };
    }
    if (code === 40) return literal();
    if (code === 60) {
      if (bytes[i + 1] !== 60) return hexadecimal();
      i += 2;
      return entries();
    }
    if (code === 91 /* [ */) {
      i++;
      const list: Value[] = [];
      for (;;) {
        skip();
        if (i >= bytes.length) return list;
        if (bytes[i] === 93) {
          i++;
          return list;
        }
        const value = next();
        // An operator does not belong in a list; readers pass over it.
        if (typeof value !== 'string') list.push(value);
      }
    }
    if (!regular(code)) {
      i++;
      return String.fromCharCode(code);
    }
    const text = word();
    if (/^[+-]*\d*\.?\d*(-\d*)?$/.test(text) && /\d/.test(text)) return parseFloat(text.replace(/^[+-]*(?=[+-])/, '')) || 0;
    return text === 'true' ? true : text === 'false' ? false : text === 'null' ? null : text;
  };

  let args: Value[] = [];
  let from = -1;
  for (;;) {
    skip();
    if (i >= bytes.length) return;
    if (from < 0) from = i;
    const value = next();
    if (typeof value !== 'string') {
      args.push(value);
      continue;
    }
    if (value === 'BI') {
      const dict = entries(true);
      i++;
      const start = i;
      const end = endOfPicture(bytes, start, dict);
      i = end.after;
      yield { op: 'BI', args: [], from, to: i, image: { dict, data: bytes.slice(start, end.data) } };
    } else {
      yield { op: value, args, from, to: i };
    }
    args = [];
    from = -1;
  }
}

/** The bytes of an inline picture may say anything, `EI` too. */
function endOfPicture(bytes: Uint8Array, start: number, dict: Dict): { data: number; after: number } {
  const value = (...keys: string[]) => dict.entries.find((entry) => keys.includes(entry.key))?.value;
  let least = start;
  if (value('F', 'Filter') === undefined) {
    // Not packed, so its size is known, where its colours are.
    const space = value('CS', 'ColorSpace');
    const parts = value('IM', 'ImageMask') === true ? 1 : isName(space) ? { G: 1, DeviceGray: 1, RGB: 3, DeviceRGB: 3, CMYK: 4, DeviceCMYK: 4 }[space.name] : 1;
    const depth = value('IM', 'ImageMask') === true ? 1 : Number(value('BPC', 'BitsPerComponent') ?? 8);
    if (parts) least = start + Math.ceil((Number(value('W', 'Width')) * parts * depth) / 8) * Number(value('H', 'Height'));
  }
  for (let i = Math.max(least, start); i < bytes.length - 1; i++) {
    if (bytes[i] !== 69 || bytes[i + 1] !== 73 || regular(bytes[i + 2])) continue;
    if (i > start && !BLANK.has(bytes[i - 1]) && i !== least) continue;
    // What follows is instructions again, which are plain letters.
    const ahead = bytes.subarray(i + 2, i + 12);
    if (ahead.every((code) => BLANK.has(code) || (code > 32 && code < 127))) return { data: i > least && BLANK.has(bytes[i - 1]) ? i - 1 : i, after: i + 2 };
  }
  throw new Unreadable('gambar sebaris tanpa akhir');
}

export function latin(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length; i += 8192) out += String.fromCharCode(...bytes.subarray(i, i + 8192));
  return out;
}

export const bytesOf = (text: string) => Uint8Array.from(text, (letter) => letter.charCodeAt(0));
