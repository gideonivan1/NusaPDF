/**
 * Signs a document's font does not have: arrows, ticks, boxes, ℃, ….
 *
 * Word and PowerPoint borrow them from another font, always the same one for
 * a sign: Cambria Math if it has it, else Segoe UI Symbol; solid squares and
 * triangles from Arial, square units from MS Gothic. Measured with some 350
 * signs in eight fonts. The line grows to the lender's height. Here only the lenders'
 * widths and heights are kept; the signs are drawn with the Symbol and
 * ZapfDingbats fonts every PDF reader brings along, stretched to those
 * widths, or put together from signs the bundled fonts do have.
 */

import type { Face } from './fonts';

export interface Lender {
  /** Windows ascent and descent, per em. */
  ascent: number;
  descent: number;
}

const MATH: Lender = { ascent: 1946 / 2048, descent: 455 / 2048 };
const SYMBOL: Lender = { ascent: 2210 / 2048, descent: 514 / 2048 };
const ARIAL: Lender = { ascent: 1854 / 2048, descent: 434 / 2048 };
const GOTHIC: Lender = { ascent: 1.013, descent: 0.287 };

/** Widths of the lenders' signs, in 2048ths of an em: "codepoint:width", base 36. */
const MATH_WIDTHS =
  '6eo:n6 6es:n6 6et:n6 6eu:n6 6ev:n6 6ew:n6 6ex:n6 6f4:n6 6f5:n6 6f6:n6 6f7:n6 6f8:n6 6f9:n6 6fa:n6 6fb:n6 6fc:n6 6fd:n6 6ir:1fg 6ix:1dz 6j5:11e 6jc:18a 6jg:177 6k5:xy 6np:w6 6og:1d9 6oh:xc 6oi:1d9 6oj:xc 6ok:1mw 6ps:zr 6pv:xe 6px:zq 6pz:xw 6q0:zg 6q1:10f 6q3:zg 6qf:rh 6ql:13z 6qo:11g 6qv:xk 6qw:xk 6qy:12r 6r8:wm 6rg:14j 6rp:16i 6te:16i 6tf:16i 6tg:16i 6ti:16i 6tj:16i 6tx:1km 6tz:1km 6ud:11q 6v9:g2 6y1:kg 6y2:kg 76o:1wb 76p:1wb 76q:1wb 76r:1wb 76s:1wb 76t:1wb 76u:1wb 76v:1wb 76w:1wb 76x:1wb 7g3:1bj 7gd:1bj 7gm:1bj 7gn:1bj 7h3:1bj 7sm:1we 7sn:1we 7so:1we 7sp:1wf 7sq:1we 7sr:1we 7ss:1we 7st:1we 7su:1we 7sv:1we 7w8:1v3 7w9:1v3 7wa:1v3';
const SYMBOL_WIDTHS =
  '7id:1be 7ie:1be 7im:1kw 7io:1d0 7ip:1d0 7iq:1d0 7iz:1cd 7j2:1cd 7kw:12y 7kz:12y 7l1:12y 7l2:12y 7pd:1kw 7pe:1kw 7pf:1kw 7pg:1od 7pi:1da 7pj:1af 7pk:1ks 7pl:1kg 7po:sg 7pp:14z 7pq:1kw 7pr:1kw 7ps:1kw 7pt:1kw 7pu:1kw 7pv:16m 7pw:19k 7px:1ah 7py:1ah 7pz:1ah 7q0:1ah 7q1:1d8 7q2:1d8 7q3:1d8 7q4:1d8 7q5:yp 7q6:12t 7q7:14e 7q8:1ea 7q9:139 7qa:1ej 7qb:1ej 7qc:1ej 7qd:1ej 7qe:1af 7qf:1af 7qh:1af 7qi:1af 7qj:1af 7qk:1af 7ql:1af 7qm:1af 7qn:1af 7qo:1bk 7qp:1ej 7qq:1ej 7qr:1ej 7qs:1ej 7qt:1ej 7qu:1ej 7qv:1ej 7qw:1ej 7qx:1ej 7qy:1ej 7qz:1ej 7r0:1ej 7r1:1ej 7r2:1ej 7r3:1ej 7r4:1ej 7r5:1ej 7r6:1ej 7r7:1ej 7r8:1ej 7r9:1ej 7ra:1ej 7rb:1ej 7rc:1ej 7rd:1ej 7re:1ej 7rf:1ej 7rh:1ad 7rj:1ec 7rk:1ec 7rl:1ec 7rm:1ec 7rq:1ej 7rs:e6 7rt:hv 7ru:p9 7rv:h9 7rw:h9 7rx:tn 7ry:tn 7s1:w5 7s2:s0 7s3:s0 7s4:1ja 7s5:133 7s6:16o 7s7:1fd 7sw:1af 7sx:1af 7sy:1af 7sz:1af 7t0:1af 7t1:1af 7t2:1af 7t3:1af 7t4:1af 7t5:1af 7t6:1af 7t7:1af 7t8:1af 7t9:1af 7ta:1af 7tb:1af 7tc:1af 7td:1af 7te:1af 7tf:1af 7tg:1kw 7tk:178 7tl:1kw 7tm:178 7tn:1d3 7to:1kw 7tp:1kw 7tq:1kw 7tr:1kw 7ts:1kw 7tt:1kw 7tu:1im 7tv:1im 7tw:1kw 7tx:1kw 7ty:1kw 7tz:yj 7u0:1kw 7u1:1kw 7u2:1kw 7u3:1kw 7u4:1kw 7u5:17f 7u6:17f 7u7:1kw 7u9:1kw 7ua:1af 7ub:1kw 7uc:1kw 7ud:1kw 7ue:1kw 7uf:1kw 7ug:1kw 7uh:1kw 7ui:1kw 7uj:1kw 7uk:1kw 7ul:1kw 7um:1kw';

export interface Sign {
  lender: Lender;
  /** Advance width, per em. */
  width: number;
}

const SIGNS = new Map<number, Sign>();
for (const [lender, widths] of [[MATH, MATH_WIDTHS], [SYMBOL, SYMBOL_WIDTHS]] as const) {
  for (const pair of widths.split(' ')) {
    const [code, width] = pair.split(':');
    SIGNS.set(parseInt(code, 36), { lender, width: parseInt(width, 36) / 2048 });
  }
}
for (const [character, width] of [['■', 0.604], ['●', 0.604], ['▲', 0.99], ['▼', 0.99], ['►', 0.99], ['◄', 0.99]] as const) SIGNS.set(character.codePointAt(0)!, { lender: ARIAL, width });
for (const character of '㎏㎜㎝㎞㎡㎥') SIGNS.set(character.codePointAt(0)!, { lender: GOTHIC, width: 1 });

export const signOf = (code: number): Sign | undefined => SIGNS.get(code);

const RAISED = '⁰⁴⁵⁶⁷⁸⁹';
const LOWERED = '₀₁₂₃₄₅₆₇₈₉';
const RINGED = '①②③④⑤⑥⑦⑧⑨⑩❶❷❸❹❺❻❼❽❾❿';

/**
 * Signs the original font does have, by the file drawn in its place or its
 * name, with their widths: missing from the open font, or not as wide in it.
 */
const OWN: Record<string, [signs: string, width: number][]> = {
  LiberationSans: [[RAISED, 0.333]],
  LiberationSerif: [[RAISED + LOWERED, 0.2998], ['℃', 1.0239], ['℉', 0.9131], ['ℑ', 0.5532], ['℘', 0.7402], ['ℜ', 0.7949], ['ℵ', 0.5923]],
  Carlito: [['′', 0.2207]],
  cambria: [['■', 0.8447], ['●▲▼►◄◗', 0.8354], ['♠♣', 0.5723], ['♦', 0.6831], ['✠', 0.8574]],
  aptos: [['′', 0.21], [RAISED + LOWERED, 0.34], [RINGED + '●☐☑✓', 0.75], ['❦', 0.77]],
};
OWN['cambria math'] = OWN.caladea = OWN.cambria;

/** Signs the open font has but the original borrows all the same. */
const BORROWED: Record<string, string> = {
  LiberationSans: LOWERED + '⇔◗',
  LiberationSerif: '⇔◗',
  LiberationMono: RAISED + LOWERED + '⇔◗',
  cambria: '⇔♥',
  'gill sans mt': RAISED + LOWERED + RINGED,
};
BORROWED['cambria math'] = BORROWED.caladea = BORROWED.cambria;
BORROWED['gill sans'] = BORROWED['gill sans mt'];

const baseOf = (file: string) => file.replace(/-.*$/, '');
/** What a font of this name, drawn with this file, does on its own. `named` fonts have widths of their own. */
export function signHabits(file: string, name: string, named: boolean): { own: Map<number, number>; borrowed: Set<number> } {
  const key = named ? name : baseOf(file);
  const own = new Map<number, number>();
  for (const [signs, width] of OWN[key] ?? []) for (const character of signs) own.set(character.codePointAt(0)!, width);
  return { own, borrowed: new Set([...(BORROWED[key] ?? '')].map((character) => character.codePointAt(0)!)) };
}

/** Part of a drawn sign, all per em: text at a place in the sign's box, or a shape. */
export type SignPart = SignText | SignShape;

export interface SignShape {
  /** SVG path in thousandths of an em from the sign's origin, y downwards. */
  path: string;
  /** Drawn as a line this thick; filled without it. */
  stroke?: number;
}

export interface SignText {
  text: string;
  face: Face;
  x: number;
  /** Above the baseline. */
  y: number;
  size: number;
  /** The width its text is stretched to. */
  width: number;
  /** Degrees it is turned, counterclockwise. */
  turn?: number;
  /** Mirrored left to right about its place. */
  flip?: boolean;
}

/** Signs that look like another, or like letters set together. */
const ALIKE: Record<string, string> = { '⟹': '⇒', '⟸': '⇐', '⟺': '⇔', '☆': '✩', '△': '∆', '▽': '∇', '◇': '◊' };
const LETTERS: Record<string, string> = { '℃': '°C', '℉': '°F', '㎏': 'kg', '㎜': 'mm', '㎝': 'cm', '㎞': 'km', '㎡': 'm²', '㎥': 'm³' };

/** How to draw a sign this wide that `face` has no glyph for; `sets` are the PDF's own symbol fonts. */
export function drawSign(code: number, width: number, face: Face, sets: Face[]): SignPart[] | undefined {
  const character = String.fromCodePoint(code);
  const from = (text: string) => [...sets, face].find((other) => other.has(text.codePointAt(0)!));
  const whole = (text: string, x = 0, y = 0, size = 1, wide = width): SignText[] | undefined => {
    const other = from(text);
    return other && [{ text, face: other, x, y, size, width: wide }];
  };

  if (LETTERS[character]) return [{ text: LETTERS[character], face, x: 0, y: 0, size: 1, width }];
  const raised = RAISED.indexOf(character);
  if (raised >= 0) return [{ text: '0456789'[raised], face, x: 0, y: 0.38, size: 0.62, width }];
  const lowered = LOWERED.indexOf(character);
  if (lowered >= 0) return [{ text: String(lowered), face, x: 0, y: -0.15, size: 0.62, width }];
  // Cambria Math's ringed digits are half as large again as the reader's.
  if (RINGED.includes(character)) return whole(character, 0, -0.35 * (width / 0.788 - 1), width / 0.788);
  if ('☐☑☒'.includes(character)) {
    // Segoe's box is 0.7 em square, centred in its width.
    const box = face.extent(0x25a1);
    const size = 0.7 / (box.top - box.bottom);
    const left = (width - 0.7) / 2;
    const parts: SignPart[] = [{ text: '□', face, x: left - box.left * size, y: -box.bottom * size, size, width: face.drawnWidth('□', size) }];
    const mark = character === '☑' ? whole('✓', left + 0.08, 0.1, 0.72, 0.54) : character === '☒' ? whole('✕', left + 0.08, 0.1, 0.72, 0.54) : [];
    return mark && [...parts, ...mark];
  }
  // Arial's solid shapes, where Arial has them in its box.
  if (character === '■') return whole('■', 0.048, 0.01, 0.667, 0.508);
  if (character === '▲' || character === '▼') return whole(character, 0.116, 0, 0.983, 0.752);
  if (character === '►' || character === '◄') {
    const part = whole('▲', 0, 0, 1, 0.766)?.[0];
    return part && [character === '►' ? { ...part, x: 0.141, y: 0.722, turn: -90 } : { ...part, x: 0.849, y: -0.045, turn: 90 }];
  }
  return whole(ALIKE[character] ?? character);
}
