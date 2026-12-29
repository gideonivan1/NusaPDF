/**
 * Rewrites the drawing instructions of a page without what lies in some areas:
 * letters, lines, outlines, and the pixels of pictures. What is not touched is
 * passed on byte for byte.
 *
 * Whatever cannot be taken out for certain throws `Unreadable`, and the page
 * is then saved as a picture instead.
 */

import { PDFArray, type PDFContext, PDFDict, PDFHexString, PDFName, type PDFObject, PDFRawStream, PDFRef } from 'pdf-lib';
import { type Area, photoWithout } from './pictures';
import {
  apply, bounds, common, corners, covers, curve, type Dot, grown, IDENTITY, inverse, lineMeets, lineWithout, type Matrix, overlap, quadMeets, type Rect, ringWithout, times,
} from './shapes';
import { contentsOf, name, numberIn, numbersIn, repacked } from './streams';
import { bytesOf, type Dict, isDict, isName, latin, numbers, type Op, operations, Unreadable, type Value } from './tokens';
import { type FontReader, fontReader } from './widths';

/** Letters to take out wherever they are, or to look for: by their number, and where they start. */
export interface Wanted {
  x: number;
  y: number;
  code: number;
  found: { font: PDFRef | PDFDict; reader: FontReader; fill: string | null; stroke: string | null } | null;
}

interface State {
  ctm: Matrix;
  /** Around whatever is clipped to. */
  clip: Rect;
  fill: string | null;
  stroke: string | null;
  masked: boolean;
  font: FontReader | null;
  fontObject: PDFObject | undefined;
  /** The instruction that set the colour, unless it goes by names of its own. */
  fillInk: string | null;
  strokeInk: string | null;
  size: number;
  letterSpace: number;
  wordSpace: number;
  stretch: number;
  leading: number;
  rise: number;
}

/** A stretch of the page with a tag, which may repeat its text in so many words. */
interface Tagged {
  hurt: boolean;
  /** Its number, by which the outline of the document knows it. */
  number: number | null;
}

export interface Eraser {
  context: PDFContext;
  areas: Area[];
  tags: Tagged[];
  /** Numbers of the tagged stretches something was taken from. */
  hurt: Set<number>;
  /** How many things were taken out. */
  count: number;
  letters?: Wanted[];
  /** Only to see which letters can be found. */
  looking?: boolean;
}

const REPEATS = ['ActualText', 'Alt', 'E'];

/** Lines that only follow the edge of an area are not in it. */
const EDGE = 0.02;
/** How far apart, in points, two readings of the file may place a letter. */
const SLACK = 0.5;
const EVERYWHERE: Rect = { x0: -1e9, y0: -1e9, x1: 1e9, y1: 1e9 };

/** The names a page's instructions use, changed on a copy: other pages may share them. */
export class Names {
  readonly dict: PDFDict;
  private readonly own = new Set<string>();
  private readonly context: PDFContext;

  constructor(context: PDFContext, resources: PDFObject | undefined) {
    this.context = context;
    this.dict = resources instanceof PDFDict ? resources.clone(context) : context.obj({});
  }

  find(kind: string, key: string): PDFObject | undefined {
    const list = this.dict.lookup(name(kind));
    return list instanceof PDFDict ? list.lookup(PDFName.of(key)) : undefined;
  }

  /** The same as it is listed, which is mostly by a reference. */
  listed(kind: string, key: string): PDFObject | undefined {
    const list = this.dict.lookup(name(kind));
    return list instanceof PDFDict ? list.get(PDFName.of(key)) : undefined;
  }

  add(kind: string, value: PDFRef | PDFDict): string {
    const list = this.dict.lookup(name(kind));
    let dict: PDFDict;
    if (list instanceof PDFDict) dict = this.own.has(kind) ? list : list.clone(this.context);
    else dict = this.context.obj({});
    this.own.add(kind);
    this.dict.set(name(kind), dict);
    let index = 1;
    while (dict.has(name(`NusaE${index}`))) index++;
    dict.set(name(`NusaE${index}`), value);
    return `NusaE${index}`;
  }
}

const start = (ctm: Matrix): State => ({
  ctm, clip: EVERYWHERE, fill: null, stroke: null, masked: false, font: null, fontObject: undefined, fillInk: '0 g', strokeInk: '0 G', size: 0, letterSpace: 0, wordSpace: 0, stretch: 1, leading: 0, rise: 0,
});

/** Null when nothing in it had to change. */
export async function contentWithout(bytes: Uint8Array, names: Names, eraser: Eraser, from?: State, depth = 0): Promise<Uint8Array | null> {
  if (depth > 16) throw new Unreadable('bersarang terlalu dalam');
  const { context, areas } = eraser;
  let state: State = from ?? start(IDENTITY);
  const saved: State[] = [];
  let line: Matrix = IDENTITY;
  let text: Matrix = IDENTITY;
  let path = new Path();
  let clipping: 'W' | 'W*' | null = null;
  const edits: { from: number; to: number; text: string }[] = [];
  const stray: Op[] = [];
  const openTags = eraser.tags.length;
  const tagged: { op: Op; tag: Tagged }[] = [];

  const cut = (op: { from: number; to: number }, replacement: string) => {
    edits.push({ from: op.from, to: op.to, text: replacement });
    eraser.count++;
    for (const tag of eraser.tags) tag.hurt = true;
  };
  const surely = () => {
    // What shows through a mask made of another drawing is in that drawing too.
    if (state.masked) throw new Unreadable('topeng transparansi');
  };

  /* ------------------------------------------------------------ letters */

  /** Whether a letter is one of those looked for. Of two alike, the nearer one is meant. */
  const isWanted = (placed: Matrix, code: Uint8Array): boolean => {
    const { font, fontObject } = state;
    if (!eraser.letters || !font?.sure || state.masked || !(fontObject instanceof PDFRef || fontObject instanceof PDFDict)) return false;
    const number = code.reduce((sum, byte) => sum * 256 + byte, 0);
    let best: Wanted | null = null;
    let least = SLACK;
    for (const one of eraser.letters) {
      if (one.code !== number || one.found) continue;
      const away = Math.hypot(one.x - placed[4], one.y - placed[5]);
      if (away < least) [best, least] = [one, away];
    }
    if (!best) return false;
    best.found = { font: fontObject, reader: font, fill: state.fillInk, stroke: state.strokeInk };
    return !eraser.looking;
  };

  const show = (op: Op, items: Value[], before = '') => {
    const { font, size, stretch, letterSpace, wordSpace, rise, ctm } = state;
    if (!font || size === 0) return;
    const out: string[] = [];
    let kept: number[] = [];
    let gap = 0;
    let taken = 0;
    const keep = () => {
      if (kept.length > 0) out.push(`<${kept.map((byte) => byte.toString(16).padStart(2, '0')).join('')}>`);
      kept = [];
    };
    const move = (by: number) => {
      text = times(font.vertical ? [1, 0, 0, 1, 0, by] : [1, 0, 0, 1, by * stretch, 0], text);
    };
    for (const item of items) {
      if (typeof item === 'number') {
        move((-item / 1000) * size);
        gap += item;
        continue;
      }
      if (!(item instanceof Uint8Array)) continue;
      let at = 0;
      for (const { bytes, advance, core, space } of font.read(item)) {
        const placed = times([size * stretch, 0, 0, size, 0, rise], times(text, ctm));
        const quad = corners(...core, placed);
        const step = advance * size + letterSpace + (space ? wordSpace : 0);
        if (areas.some((area) => quadMeets(quad, area)) || isWanted(placed, item.subarray(at, at + bytes))) {
          taken++;
          gap -= (step / size) * 1000;
        } else {
          if (Math.abs(gap) > 1e-6) {
            keep();
            out.push(short(gap, 4));
            gap = 0;
          }
          for (let i = 0; i < bytes && at + i < item.length; i++) kept.push(item[at + i]);
        }
        at += bytes;
        move(step);
      }
    }
    if (taken === 0) return;
    if (!font.sure) throw new Unreadable('lebar huruf');
    surely();
    keep();
    if (Math.abs(gap) > 1e-6) out.push(short(gap, 4));
    cut(op, `${before}[${out.join(' ')}] TJ`);
  };

  const nextLine = (x: number, y: number) => {
    line = times([1, 0, 0, 1, x, y], line);
    text = line;
  };

  /* ------------------------------------------------------------ outlines */

  const paint = (op: Op) => {
    const how = PAINTS[op.op];
    const clip = clipping;
    const done = path;
    path = new Path();
    clipping = null;
    const all = done.parts;
    if (all.length > 0 && clip) state = { ...state, clip: common(state.clip, bounds(all.flatMap((part) => part.dots))) };
    if (all.length === 0) return;

    const inner = areas.map((area) => grown(area, -EDGE)).filter((area) => area.x0 < area.x1 && area.y0 < area.y1);
    const filled = how.fill !== null || clip !== null;
    const met = all.map((part) => {
      const dots = filled && !part.closed && part.dots.length > 1 ? [...part.dots, part.dots[0]] : part.dots;
      return inner.some((area) => lineMeets(dots, area));
    });

    // A pattern holds drawings of its own, also where no edge runs.
    const patterned = (how.fill !== null && isTiled(state.fill)) || (how.stroke && isTiled(state.stroke));
    if (patterned) {
      const rings = all.map((part) => part.dots);
      if (met.includes(true) || inner.some((area) => covers(rings, [(area.x0 + area.x1) / 2, (area.y0 + area.y1) / 2], how.fill === 'even'))) throw new Unreadable('pola');
    }
    if (!met.includes(true)) return;

    const back = inverse(state.ctm);
    if (!back) return;
    surely();
    if (done.mixed) throw new Unreadable('garis yang disela');
    // The box that text or a picture is held to says nothing of what is in it.
    const plainClip = clip !== null && all.every((part, index) => !met[index] || part.box);
    if (how.fill === null && !how.stroke && plainClip) return;

    const digits = Math.min(8, Math.max(2, 3 + Math.ceil(Math.log10(Math.hypot(state.ctm[0], state.ctm[1]) || 1))));
    const spell = (dots: Dot[], close: boolean) => `${dots.map((dot, index) => `${apply(back, dot).map((value) => short(value, digits)).join(' ')} ${index === 0 ? 'm' : 'l'}`).join(' ')}${close ? ' h' : ''}`;
    const whole = (index: number) => latin(bytes.subarray(all[index].from, all[index].to));
    const outlines = () =>
      all.flatMap((part, index) => (met[index] ? inner.reduce((rings, area) => rings.flatMap((ring) => ringWithout(ring, area)), [part.dots]).map((ring) => spell(ring, true)) : [whole(index)])).join('\n');
    const strokes = () =>
      all.flatMap((part, index) => (met[index] ? inner.reduce((lines, area) => lines.flatMap((one) => lineWithout(one, area)), [part.closed ? [...part.dots, part.dots[0]] : part.dots]).map((one) => spell(one, false)) : [whole(index) + (how.close && !part.closed ? ' h' : '')])).join('\n');

    const out: string[] = [];
    if (how.fill) out.push(outlines(), how.fill === 'even' ? 'f*' : 'f');
    if (how.stroke) out.push(strokes(), 'S');
    // A clip that leaves nothing still has to hide what follows it.
    if (clip) out.push(plainClip ? all.map((_, index) => whole(index)).join('\n') : outlines() || '0 0 m', clip, 'n');
    cut({ from: all[0].from, to: op.to }, out.join('\n'));
  };

  const isTiled = (pattern: string | null) => {
    if (pattern === null) return false;
    const found = names.find('Pattern', pattern);
    if (!(found instanceof PDFDict)) return true;
    const shading = found.lookup(name('Shading'));
    return numberIn(found, 'PatternType') !== 2 || isMesh(shading);
  };

  /* ------------------------------------------------- pictures and forms */

  const picture = async (op: Op, stream: PDFRawStream) => {
    const quad = corners(0, 0, 1, 1, state.ctm);
    const reached = areas.filter((area) => quadMeets(quad, grown(area, -EDGE)));
    if (reached.length === 0) return;
    surely();
    if (stream.dict.lookup(name('ImageMask'))?.toString() === 'true' && isTiled(state.fill)) throw new Unreadable('pola');
    if (reached.some((area) => quad.every(([x, y]) => x >= area.x0 - EDGE && x <= area.x1 + EDGE && y >= area.y0 - EDGE && y <= area.y1 + EDGE))) return cut(op, '');
    const own = await photoWithout(context, stream, state.ctm, reached);
    cut(op, `/${names.add('XObject', context.register(own))} Do`);
  };

  const form = async (op: Op, stream: PDFRawStream) => {
    const { dict } = stream;
    const matrix = numbersIn(dict.lookup(name('Matrix')));
    const ctm = times(matrix.length === 6 ? (matrix as Matrix) : IDENTITY, state.ctm);
    const box = numbersIn(dict.lookup(name('BBox')));
    let { clip } = state;
    if (box.length === 4) clip = common(clip, bounds(corners(box[0], box[1], box[2], box[3], ctm)));
    const resources = dict.lookup(name('Resources'));
    const inside = resources instanceof PDFDict ? new Names(context, resources) : names;
    const changed = await contentWithout(contentsOf(stream), inside, eraser, { ...state, ctm, clip }, depth + 1);
    if (!changed) return;
    const own = repacked(context, dict, changed);
    if (inside !== names) own.dict.set(name('Resources'), inside.dict);
    edits.push({ from: op.from, to: op.to, text: `/${names.add('XObject', context.register(own))} Do` });
  };

  /* ------------------------------------------------- one after the other */

  for (const op of operations(bytes)) {
    const { args } = op;
    const values = numbers(args);
    const [a = 0, b = 0, c = 0, d = 0, e = 0, f = 0] = values;
    const last = args[args.length - 1];
    const at = (x: number, y: number) => apply(state.ctm, [x, y]);

    switch (op.op) {
      case 'q':
        saved.push(state);
        break;
      case 'Q':
        if (saved.length === 0) stray.push(op);
        state = saved.pop() ?? state;
        break;
      case 'cm':
        if (values.length === 6) state = { ...state, ctm: times([a, b, c, d, e, f], state.ctm) };
        break;
      case 'gs': {
        const settings = isName(last) ? names.find('ExtGState', last.name) : undefined;
        if (!(settings instanceof PDFDict)) break;
        const mask = settings.lookup(name('SMask'));
        if (mask) state = { ...state, masked: mask instanceof PDFDict };
        const font = settings.lookup(name('Font'));
        if (font instanceof PDFArray) state = { ...state, font: fontReader(font.lookup(0)), fontObject: font.get(0), size: numbersIn(font)[1] ?? 0 };
        break;
      }

      case 'g':
      case 'rg':
      case 'k':
        state = { ...state, fill: null, fillInk: `${values.map((value) => short(value, 4)).join(' ')} ${op.op}` };
        break;
      case 'cs':
        state = { ...state, fill: null, fillInk: null };
        break;
      case 'G':
      case 'RG':
      case 'K':
        state = { ...state, stroke: null, strokeInk: `${values.map((value) => short(value, 4)).join(' ')} ${op.op}` };
        break;
      case 'CS':
        state = { ...state, stroke: null, strokeInk: null };
        break;
      case 'sc':
      case 'scn':
        state = { ...state, fill: isName(last) ? last.name : null, fillInk: null };
        break;
      case 'SC':
      case 'SCN':
        state = { ...state, stroke: isName(last) ? last.name : null, strokeInk: null };
        break;

      case 'm':
        path.move(op, at(a, b));
        break;
      case 'l':
        path.add(op, [at(a, b)]);
        break;
      case 'c':
        path.add(op, curve(path.pen ?? at(a, b), at(a, b), at(c, d), at(e, f)));
        break;
      case 'v':
        path.add(op, curve(path.pen ?? at(a, b), path.pen ?? at(a, b), at(a, b), at(c, d)));
        break;
      case 'y':
        path.add(op, curve(path.pen ?? at(a, b), at(a, b), at(c, d), at(c, d)));
        break;
      case 'h':
        path.close(op);
        break;
      case 're':
        path.rectangle(op, corners(a, b, a + c, b + d, state.ctm));
        break;
      case 'W':
      case 'W*':
        clipping = op.op;
        break;
      case 'sh': {
        const shading = isName(last) ? names.find('Shading', last.name) : undefined;
        if (isMesh(shading) && areas.some((area) => overlap(area, state.clip))) throw new Unreadable('gradasi');
        break;
      }

      case 'BT':
        line = IDENTITY;
        text = IDENTITY;
        break;
      case 'Tf':
        state = { ...state, font: fontReader(isName(args[0]) ? names.find('Font', args[0].name) : undefined), fontObject: isName(args[0]) ? names.listed('Font', args[0].name) : undefined, size: a };
        break;
      case 'Tc':
        state = { ...state, letterSpace: a };
        break;
      case 'Tw':
        state = { ...state, wordSpace: a };
        break;
      case 'Tz':
        state = { ...state, stretch: a / 100 };
        break;
      case 'TL':
        state = { ...state, leading: a };
        break;
      case 'Ts':
        state = { ...state, rise: a };
        break;
      case 'Td':
        nextLine(a, b);
        break;
      case 'TD':
        state = { ...state, leading: -b };
        nextLine(a, b);
        break;
      case 'Tm':
        line = [a, b, c, d, e, f];
        text = line;
        break;
      case 'T*':
        nextLine(0, -state.leading);
        break;
      case 'Tj':
        show(op, args);
        break;
      case 'TJ':
        show(op, Array.isArray(last) ? last : []);
        break;
      case "'":
        nextLine(0, -state.leading);
        show(op, args, 'T* ');
        break;
      case '"':
        state = { ...state, wordSpace: a, letterSpace: b };
        nextLine(0, -state.leading);
        show(op, args.slice(2), `${short(a, 4)} Tw ${short(b, 4)} Tc T* `);
        break;

      case 'BMC':
      case 'BDC': {
        const properties = isName(last) && op.op === 'BDC' ? names.find('Properties', last.name) : undefined;
        const number = isDict(last) ? last.entries.find((entry) => entry.key === 'MCID')?.value : properties instanceof PDFDict ? numberIn(properties, 'MCID') : undefined;
        const tag = { hurt: false, number: typeof number === 'number' ? number : null };
        tagged.push({ op, tag });
        eraser.tags.push(tag);
        break;
      }
      case 'EMC':
        if (eraser.tags.length > openTags) eraser.tags.pop();
        break;

      case 'BI':
        await picture(op, inline(op, names, context));
        break;
      case 'Do': {
        const found = isName(last) ? names.find('XObject', last.name) : undefined;
        if (!(found instanceof PDFRawStream)) break;
        const kind = found.dict.lookup(name('Subtype'));
        if (kind === name('Image')) await picture(op, found);
        else if (kind === name('Form')) await form(op, found);
        break;
      }

      default:
        if (op.op in PAINTS) paint(op);
    }
    // Something else between the start of an outline and its painting.
    if (path.parts.length > 0 && !OUTLINES.has(op.op)) path.mixed = true;
  }
  eraser.tags.length = openTags;

  for (const { op, tag } of tagged) {
    if (!tag.hurt) continue;
    if (tag.number !== null) eraser.hurt.add(tag.number);
    const last = op.args[op.args.length - 1];
    if (isDict(last) && last.entries.some(({ key }) => REPEATS.includes(key))) {
      edits.push({ from: op.from, to: op.to, text: `${latin(bytes.subarray(op.from, bytes.indexOf(60, op.from)))}<<${withoutRepeats(last, bytes)}>> BDC` });
    } else if (isName(last) && op.op === 'BDC') {
      const properties = names.find('Properties', last.name);
      if (!(properties instanceof PDFDict) || !REPEATS.some((key) => properties.has(name(key)))) continue;
      const own = properties.clone(context);
      for (const key of REPEATS) own.delete(name(key));
      const tagName = isName(op.args[0]) ? PDFName.of(op.args[0].name).toString() : '/Span';
      edits.push({ from: op.from, to: op.to, text: `${tagName} /${names.add('Properties', own)} BDC` });
    }
  }
  if (edits.length === 0) return null;
  if (eraser.letters && depth === 0) {
    // What is set in their place comes after all this, which must leave no state behind.
    for (const op of stray) edits.push({ from: op.from, to: op.to, text: '' });
    edits.push({ from: bytes.length, to: bytes.length, text: `\n${'Q '.repeat(saved.length)}` });
  }

  edits.sort((one, other) => one.from - other.from);
  const out: string[] = [];
  let done = 0;
  for (const edit of edits) {
    if (edit.from < done) throw new Unreadable('perubahan bertumpuk');
    out.push(latin(bytes.subarray(done, edit.from)), ' ', edit.text, ' ');
    done = edit.to;
  }
  out.push(latin(bytes.subarray(done)));
  return bytesOf(out.join(''));
}

const withoutRepeats = (dict: Dict, bytes: Uint8Array) => dict.entries.filter(({ key }) => !REPEATS.includes(key)).map(({ from, to }) => latin(bytes.subarray(from, to))).join(' ');

/** Shadings that hold a colour for each of many points, which can add up to a picture. */
function isMesh(object: PDFObject | undefined): boolean {
  const dict = object instanceof PDFRawStream ? object.dict : object;
  return dict instanceof PDFDict && (numberIn(dict, 'ShadingType') ?? 0) >= 4;
}

const PAINTS: Record<string, { fill: 'even' | 'whole' | null; stroke: boolean; close: boolean }> = {
  f: { fill: 'whole', stroke: false, close: false },
  F: { fill: 'whole', stroke: false, close: false },
  'f*': { fill: 'even', stroke: false, close: false },
  B: { fill: 'whole', stroke: true, close: false },
  'B*': { fill: 'even', stroke: true, close: false },
  b: { fill: 'whole', stroke: true, close: true },
  'b*': { fill: 'even', stroke: true, close: true },
  S: { fill: null, stroke: true, close: false },
  s: { fill: null, stroke: true, close: true },
  n: { fill: null, stroke: false, close: false },
};
const OUTLINES = new Set(['m', 'l', 'c', 'v', 'y', 'h', 're', 'W', 'W*']);

interface Part {
  /** On the page, curves as short lines. */
  dots: Dot[];
  closed: boolean;
  /** Drawn as an upright rectangle. */
  box: boolean;
  from: number;
  to: number;
}

class Path {
  parts: Part[] = [];
  /** Its parts cannot be told apart in the bytes. */
  mixed = false;
  pen: Dot | null = null;

  move(op: Op, dot: Dot) {
    this.parts.push({ dots: [dot], closed: false, box: false, from: op.from, to: op.to });
    this.pen = dot;
  }

  add(op: Op, dots: Dot[]) {
    const part = this.parts[this.parts.length - 1];
    if (!part) return;
    if (part.closed) {
      // After closing, a line goes on from where the outline began.
      this.parts.push({ dots: [part.dots[0], ...dots], closed: false, box: false, from: op.from, to: op.to });
      this.pen = dots[dots.length - 1];
      this.mixed = true;
      return;
    }
    part.dots.push(...dots);
    part.to = op.to;
    this.pen = dots[dots.length - 1];
  }

  close(op: Op) {
    const part = this.parts[this.parts.length - 1];
    if (!part) return;
    part.closed = true;
    part.to = op.to;
    [this.pen] = part.dots;
  }

  rectangle(op: Op, dots: Dot[]) {
    this.parts.push({ dots, closed: true, box: true, from: op.from, to: op.to });
    [this.pen] = dots;
  }
}

/** A picture written among the instructions, as one that stands by itself. */
function inline(op: Op, names: Names, context: PDFContext): PDFRawStream {
  const { dict, data } = op.image!;
  const long: Record<string, string> = { BPC: 'BitsPerComponent', CS: 'ColorSpace', D: 'Decode', DP: 'DecodeParms', F: 'Filter', H: 'Height', IM: 'ImageMask', I: 'Interpolate', W: 'Width' };
  const values: Record<string, string> = { G: 'DeviceGray', RGB: 'DeviceRGB', CMYK: 'DeviceCMYK', I: 'Indexed', AHx: 'ASCIIHexDecode', A85: 'ASCII85Decode', LZW: 'LZWDecode', Fl: 'FlateDecode', RL: 'RunLengthDecode', CCF: 'CCITTFaxDecode', DCT: 'DCTDecode' };
  const turned = (value: Value): PDFObject => {
    if (isName(value)) return name(values[value.name] ?? value.name);
    if (value instanceof Uint8Array) return PDFHexString.of([...value].map((byte) => byte.toString(16).padStart(2, '0')).join(''));
    if (Array.isArray(value)) {
      const list = context.obj([]);
      for (const item of value) list.push(turned(item));
      return list;
    }
    if (isDict(value)) {
      const out = context.obj({});
      for (const entry of value.entries) out.set(name(entry.key), turned(entry.value));
      return out;
    }
    return context.obj(value as number);
  };
  const own = context.obj({ Type: 'XObject', Subtype: 'Image' });
  for (const { key, value } of dict.entries) own.set(name(long[key] ?? key), turned(value));
  const space = own.get(name('ColorSpace'));
  if (space instanceof PDFName) {
    const named = names.find('ColorSpace', space.decodeText());
    if (named) own.set(name('ColorSpace'), named);
  }
  return PDFRawStream.of(own, data);
}

export function short(value: number, digits: number): string {
  const text = value.toFixed(digits);
  return text.includes('.') ? text.replace(/\.?0+$/, '').replace(/^-0$/, '0') : text;
}
