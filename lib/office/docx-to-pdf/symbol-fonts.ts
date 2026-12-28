/**
 * The Windows symbol fonts: Symbol, Wingdings, Wingdings 2 and 3, Webdings.
 *
 * Text in them is not letters but signs by number: "a" set in Symbol is α,
 * in Wingdings 2 an ornament. Word and PowerPoint store the number as typed
 * ("a"), or in Unicode's private area (U+F061); mapSymbols makes them all the
 * latter. This file knows, for each number, how wide the sign is and the box
 * its ink fills (numbers only, from the Windows fonts), and what to draw in
 * that box: a sign of the Symbol or ZapfDingbats font every PDF reader has, or
 * a plain shape. Pictures with neither (mailboxes, zodiac signs, Webdings'
 * scenes) show as a bullet, as wide as the original.
 */

import type { Face } from './fonts';
import type { SignPart } from './signs';

/** Left, bottom, right, top of the ink, per em. */
type Box = [left: number, bottom: number, right: number, top: number];
type Point = [x: number, y: number];

interface Kit {
  /** The face the text is set in: ordinary characters. */
  face: Face;
  /** The PDF's own Symbol and ZapfDingbats. */
  sets: Face[];
}

type Recipe = (box: Box, kit: Kit) => SignPart[];

/* ------------------------------------------------------------- signs */

/** Ink of the ZapfDingbats signs used here, in hundredths of an em. */
const DINGBATS: Record<string, Box> = {
  '①': [4, -1, 76, 71], '②': [4, -1, 76, 71], '③': [4, -1, 76, 71], '④': [4, -1, 76, 71], '⑤': [4, -1, 76, 71], '⑥': [4, -1, 76, 71], '⑦': [4, -1, 76, 71], '⑧': [4, -1, 76, 71],
  '⑨': [4, -1, 76, 71], '⑩': [4, -1, 76, 71], '☎': [4, 6, 66, 65], '☛': [2, 14, 93, 54], '☞': [2, 13, 92, 54], '♠': [6, 0, 57, 74], '♣': [9, 0, 69, 70], '♥': [4, -1, 66, 71],
  '♦': [7, -1, 53, 74], '✁': [1, 13, 96, 58], '✂': [1, 10, 94, 57], '✆': [15, -6, 74, 70], '✇': [6, 4, 73, 67], '✈': [0, 14, 79, 59], '✉': [4, 14, 66, 56], '✌': [8, -5, 47, 71],
  '✍': [2, 2, 82, 65], '✎': [11, 0, 77, 65], '✐': [14, -6, 80, 60], '✒': [6, -8, 90, 74], '✓': [4, -1, 72, 71], '✔': [4, -1, 81, 71], '✖': [3, 1, 73, 70], '✗': [0, -7, 57, 66],
  '✞': [4, 0, 52, 70], '✠': [4, 11, 54, 60], '✡': [4, -1, 66, 70], '✪': [4, -1, 76, 71], '✯': [4, -1, 80, 70], '✰': [4, -1, 89, 71], '✵': [4, -2, 76, 70], '✿': [7, 1, 76, 67],
  '❀': [7, 1, 76, 67], '❄': [2, 0, 67, 69], '❍': [4, -1, 84, 71], '❑': [4, 0, 73, 70], '❒': [4, 0, 73, 70], '❖': [4, -1, 75, 71], '❝': [4, 23, 64, 70], '❞': [4, 23, 64, 70],
  '❤': [4, 5, 88, 65], '❧': [1, 7, 75, 59], '❶': [4, -1, 76, 71], '❷': [4, -1, 76, 71], '❸': [4, -1, 76, 71], '❹': [4, -1, 76, 71], '❺': [4, -1, 76, 71], '❻': [4, -1, 76, 71],
  '❼': [4, -1, 76, 71], '❽': [4, -1, 76, 71], '❾': [4, -1, 76, 71], '❿': [4, -1, 76, 71], '➢': [4, 10, 89, 59], '➲': [5, 0, 72, 68],
};

/** A sign stretched into the box: turned by quarters, or mirrored. */
const sign =
  (text: string, turn: 0 | 90 | -90 = 0, flip = false): Recipe =>
  ([left, bottom, right, top], { face, sets }) => {
    const code = text.codePointAt(0)!;
    const known = DINGBATS[text];
    const from = known ? sets[1] : face.has(code) ? face : undefined;
    if (!from) return [];
    const ink = known ? { left: known[0] / 100, bottom: known[1] / 100, right: known[2] / 100, top: known[3] / 100 } : from.extent(code);
    const [wide, tall] = turn ? [top - bottom, right - left] : [right - left, top - bottom];
    const along = wide / Math.max(0.01, ink.right - ink.left);
    const size = tall / Math.max(0.01, ink.top - ink.bottom);
    const part = { text, face: from, size, width: from.drawnWidth(text, 1) * along };
    if (turn === 90) return [{ ...part, x: left + size * ink.top, y: bottom - along * ink.left, turn }];
    if (turn === -90) return [{ ...part, x: left - size * ink.bottom, y: top + along * ink.left, turn }];
    if (flip) return [{ ...part, x: right + along * ink.left, y: bottom - size * ink.bottom, flip }];
    return [{ ...part, x: left - along * ink.left, y: bottom - size * ink.bottom }];
  };

/* ------------------------------------------------------------ shapes */

const trace = (points: Point[]) => points.map(([x, y], at) => `${at ? 'L' : 'M'}${(x * 1000).toFixed(1)} ${(-y * 1000).toFixed(1)}`).join('');
const filled = (points: Point[]): SignPart => ({ path: `${trace(points)}Z` });
const stroked = (width: number, points: Point[], closed = false): SignPart => ({ path: trace(points) + (closed ? 'Z' : ''), stroke: width });

/** The box less a margin: strokes run inside the ink's edge. */
const inset = ([left, bottom, right, top]: Box, by: number): Box => [left + by, bottom + by, right - by, top - by];
/** Points of a unit square, y up, put into the box. */
const placed = ([left, bottom, right, top]: Box, points: Point[]): Point[] => points.map(([x, y]) => [left + x * (right - left), bottom + y * (top - bottom)]);
const corners = (box: Box) => placed(box, [[0, 0], [1, 0], [1, 1], [0, 1]]);
const edges = (box: Box) => placed(box, [[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]]);

const oval = ([left, bottom, right, top]: Box) => {
  const [rx, ry] = [(right - left) * 500, (top - bottom) * 500];
  const y = (-(bottom + top) * 500).toFixed(1);
  const arc = `A${rx.toFixed(1)} ${ry.toFixed(1)} 0 1 0`;
  return `M${(left * 1000).toFixed(1)} ${y}${arc} ${(right * 1000).toFixed(1)} ${y}${arc} ${(left * 1000).toFixed(1)} ${y}Z`;
};

const all =
  (...recipes: Recipe[]): Recipe =>
  (box, kit) =>
    recipes.flatMap((recipe) => recipe(box, kit));
/** A recipe in part of the box: how far in from each side, as shares of it. */
const within =
  (left: number, bottom: number, right: number, top: number, recipe: Recipe): Recipe =>
  ([l, b, r, t], kit) =>
    recipe([l + left * (r - l), b + bottom * (t - b), r - right * (r - l), t - top * (t - b)], kit);
const centred = (share: number, recipe: Recipe) => within((1 - share) / 2, (1 - share) / 2, (1 - share) / 2, (1 - share) / 2, recipe);

const disc: Recipe = (box) => [{ path: oval(box) }];
const ring = (width: number): Recipe => (box) => [{ path: oval(inset(box, width / 2)), stroke: width }];
const square: Recipe = (box) => [filled(corners(box))];
const frame = (width: number): Recipe => (box) => [stroked(width, corners(inset(box, width / 2)), true)];
const diamond: Recipe = (box) => [filled(edges(box))];
const diamondFrame = (width: number): Recipe => (box) => [stroked(width, edges(inset(box, width * 0.7)), true)];
const fill = (...points: Point[]): Recipe => (box) => [filled(placed(box, points))];
const line = (width: number, ...points: Point[]): Recipe => (box) => [stroked(width, placed(inset(box, width / 2), points))];
const outline = (width: number, ...points: Point[]): Recipe => (box) => [stroked(width, placed(inset(box, width / 2), points), true)];
const cross = (width: number) => all(line(width, [0, 0], [1, 1]), line(width, [0, 1], [1, 0]));
const plus = (width: number) => all(line(width, [0, 0.5], [1, 0.5]), line(width, [0.5, 0], [0.5, 1]));

/** Points around a centre, stretched to touch all sides of the box. */
const fitted = (points: Point[]): Point[] => {
  const [xs, ys] = [points.map(([x]) => x), points.map(([, y]) => y)];
  const [x0, y0] = [Math.min(...xs), Math.min(...ys)];
  const [w, h] = [Math.max(...xs) - x0 || 1, Math.max(...ys) - y0 || 1];
  return points.map(([x, y]) => [(x - x0) / w, (y - y0) / h]);
};
const around = (count: number, radius: (index: number) => number, from = 90): Point[] =>
  Array.from({ length: count }, (_, index) => {
    const angle = ((from + (index * 360) / count) * Math.PI) / 180;
    return [Math.cos(angle) * radius(index), Math.sin(angle) * radius(index)];
  });
const polygon = (count: number, from = 90) => fill(...fitted(around(count, () => 1, from)));
/** A star of `count` points, its hollows `inner` of the way out. */
const star = (count: number, inner: number) => fill(...fitted(around(count * 2, (index) => (index % 2 ? inner : 1))));
const starFrame = (width: number, count: number, inner: number) => outline(width, ...fitted(around(count * 2, (index) => (index % 2 ? inner : 1))));
const asterisk =
  (count: number, width: number): Recipe =>
  (box) => {
    const points = placed(inset(box, width / 2), fitted([...around(count, () => 1), [0, 0]]));
    return points.slice(0, -1).map((point) => stroked(width, [points[count], point]));
  };

/** A clock: Wingdings has the hours, Wingdings 2 the half hours. */
const clock =
  (hours: number): Recipe =>
  (box, kit) => {
    const hand = (turns: number, length: number): Point => [0.5 + Math.sin(turns * 2 * Math.PI) * length, 0.5 + Math.cos(turns * 2 * Math.PI) * length];
    return all(ring(0.03), line(0.04, hand(hours / 12, 0.26), [0.5, 0.5], hand(hours % 1, 0.38)))(box, kit);
  };

/** The compass points arrows go to, in degrees. */
const [EAST, NORTHEAST, NORTH, NORTHWEST, WEST, SOUTHWEST, SOUTH, SOUTHEAST] = [0, 45, 90, 135, 180, 225, 270, 315];
const turned = (points: Point[], degrees: number): Point[] => {
  const angle = (degrees * Math.PI) / 180;
  return points.map(([x, y]) => [x * Math.cos(angle) - y * Math.sin(angle), x * Math.sin(angle) + y * Math.cos(angle)]);
};
/** An open-headed arrow: a line and two barbs. */
const arrow =
  (degrees: number, width: number): Recipe =>
  (box) => {
    const [tail, tip, one, other] = placed(inset(box, width * 0.6), fitted(turned([[0, 0], [1, 0], [0.58, 0.42], [0.58, -0.42]], degrees)));
    return [stroked(width, [tail, tip]), stroked(width, [one, tip, other])];
  };
/** A solid-headed arrow in one piece: how thick its shaft is against its head, and how long the head. */
const SOLID = (shaft: number, head: number): Point[] => [[0, shaft / 2], [1 - head, shaft / 2], [1 - head, 0.5], [1, 0], [1 - head, -0.5], [1 - head, -shaft / 2], [0, -shaft / 2]];
const solidArrow = (degrees: number, shaft = 0.2, head = 0.4) => fill(...fitted(turned(SOLID(shaft, head), degrees)));
const hollowArrow = (degrees: number, width = 0.04) => outline(width, ...fitted(turned(SOLID(0.5, 0.45), degrees)));
const DOUBLE: Point[] = [[0, 0], [0.3, 0.5], [0.3, 0.22], [0.7, 0.22], [0.7, 0.5], [1, 0], [0.7, -0.5], [0.7, -0.22], [0.3, -0.22], [0.3, -0.5]];
const TRIANGLE: Point[] = [[0, 0.5], [1, 0], [0, -0.5]];
const triangle = (degrees: number) => fill(...fitted(turned(TRIANGLE, degrees)));
const triangleFrame = (degrees: number, width: number) => outline(width, ...fitted(turned(TRIANGLE, degrees)));

const LINES = [0.25, 0.4, 0.55, 0.7];
const page = (lines: boolean): Recipe => all(frame(0.03), ...(lines ? LINES.map((y) => line(0.03, [0.2, y], [0.8, y])) : []));
const pages = (lines: boolean): Recipe => all(within(0.2, 0.2, 0, 0, frame(0.03)), within(0, 0, 0.2, 0.2, page(lines)));
/** A face: how far the corners of its mouth are above its middle. */
const smile = (lift: number) =>
  all(ring(0.05), within(0.28, 0.56, 0.6, 0.32, disc), within(0.6, 0.56, 0.28, 0.32, disc), line(0.04, [0.26, 0.32 + lift], [0.38, 0.32 - lift / 3], [0.5, 0.32 - lift / 1.6], [0.62, 0.32 - lift / 3], [0.74, 0.32 + lift]));

/* -------------------------------------------------------------- fonts */

type Entries = [code: number, ...recipes: Recipe[]][];
/** Entries give a recipe for a number, or for that number and those after it. */
const table = (entries: Entries) => new Map(entries.flatMap(([code, ...recipes]) => recipes.map((recipe, at) => [code + at, recipe] as const)));
const signs = (text: string, turn: 0 | 90 | -90 = 0) => [...text].map((character) => sign(character, turn));
const ROUND = [EAST, WEST, NORTH, SOUTH];
/** Left, right, up, down, then up left, up right, down left, down right. */
const EIGHT = [WEST, EAST, NORTH, SOUTH, NORTHWEST, NORTHEAST, SOUTHWEST, SOUTHEAST];
const RINGED = '①②③④⑤⑥⑦⑧⑨⑩';
const SOLID_RINGED = '❶❷❸❹❺❻❼❽❾❿';
const nought = all(ring(0.04), centred(0.5, sign('0')));
const boxed = (width: number, mark: Recipe) => all(frame(width), centred(0.62, mark));

const WINGDINGS = table([
  [0x21, sign('✎'), sign('✂'), sign('✁')],
  [0x28, sign('☎'), sign('✆'), sign('✉'), sign('✉')],
  [0x30, outline(0.03, [0, 0], [0, 0.92], [0.08, 1], [0.35, 1], [0.42, 0.9], [1, 0.9], [1, 0])],
  [0x32, page(true), page(true), pages(true)],
  [0x36, all(line(0.04, [0, 0], [1, 0], [0, 1], [1, 1], [0, 0]), within(0.2, 0.02, 0.2, 0.8, triangle(NORTH)))],
  [0x3e, sign('✇'), sign('✍'), sign('✍'), sign('✌')],
  [0x45, sign('☞', 0, true), sign('☞'), sign('☞', 90), sign('☞', -90)],
  [0x4a, smile(0.1), smile(0), smile(-0.1)],
  [0x51, sign('✈'), sign('☼')],
  [0x54, sign('❄'), sign('✞'), sign('✞')],
  [0x58, sign('✠'), sign('✡')],
  [0x6b, sign('&'), disc, sign('❍'), square, frame(0.09), frame(0.16), sign('❑'), sign('❒'), diamond, diamond, diamond, sign('❖'), diamond, boxed(0.06, cross(0.05)), all(frame(0.06), line(0.06, [0.05, 0.1], [0.5, 0.75], [0.95, 0.1]))],
  [0x7b, sign('❀'), sign('✿'), sign('❝'), sign('❞')],
  [0x80, nought, ...signs(RINGED)],
  [0x8c, ...signs(SOLID_RINGED)],
  [0x96, sign('❧'), sign('❧', 0, true), sign('❧'), sign('❧', 0, true), sign('❧'), sign('❧', 0, true), sign('❧'), sign('❧', 0, true)],
  [0x9e, disc, disc, square, ring(0.07), ring(0.14), ring(0.24), all(ring(0.07), centred(0.35, disc)), all(ring(0.05), centred(0.6, ring(0.05)), centred(0.2, disc)), sign('❍'), square, frame(0.06)],
  [0xa9, star(3, 0.2), star(4, 0.3), star(5, 0.4), star(6, 0.45), star(8, 0.6), star(12, 0.75), sign('✵')],
  [0xb0, all(centred(0.55, frame(0.03)), plus(0.02)), all(centred(0.65, ring(0.03)), plus(0.02)), starFrame(0.04, 4, 0.4), starFrame(0.04, 4, 0.45), all(diamondFrame(0.04), centred(0.5, sign('?'))), sign('✪'), sign('✰')],
  [0xb7, ...Array.from({ length: 12 }, (_, at) => clock(at + 1))],
  [0xcd, ...Array.from({ length: 8 }, (_, at) => sign('❧', 0, at % 2 === 1))],
  [0xd5, all(outline(0.05, [0, 0.5], [0.3, 0], [1, 0], [1, 1], [0.3, 1]), within(0.38, 0.25, 0.15, 0.25, cross(0.05))), all(outline(0.05, [1, 0.5], [0.7, 0], [0, 0], [0, 1], [0.7, 1]), within(0.15, 0.25, 0.38, 0.25, cross(0.05)))],
  [0xd7, sign('➢', 0, true), sign('➢'), sign('➢', 90), sign('➢', -90), sign('➲', 0, true), sign('➲'), sign('➲', 90), sign('➲', -90)],
  [0xdf, ...EIGHT.map((degrees) => arrow(degrees, 0.08)), ...EIGHT.map((degrees) => arrow(degrees, 0.17))],
  [0xef, ...EIGHT.slice(0, 4).map((degrees) => hollowArrow(degrees)), outline(0.04, ...fitted(DOUBLE)), outline(0.04, ...fitted(turned(DOUBLE, 90))), ...EIGHT.slice(4).map((degrees) => hollowArrow(degrees)), frame(0.05), frame(0.05), sign('✖'), sign('✓'), boxed(0.09, sign('✖')), all(frame(0.09), within(0.16, 0.2, 0.1, 0.12, sign('✓')))],
]);

const WINGDINGS2 = table([
  [0x21, sign('✎'), sign('✒'), sign('✐'), sign('✎'), sign('✂'), sign('✂'), sign('☎')],
  [0x29, page(false), frame(0.03), pages(false), page(true), page(true), pages(true), page(false), frame(0.03), pages(false)],
  [0x38, all(ring(0.04), centred(0.35, disc))],
  [0x3e, sign('☞', 0, true), sign('☞'), sign('☛', 0, true), sign('☛'), sign('☞', 0, true), sign('☞'), sign('☛', 0, true), sign('☛'), sign('☞', 90), sign('☞', -90), sign('☛', 90), sign('☛', -90), sign('☞', 90), sign('☞', -90), sign('☛', 90), sign('☛', -90)],
  [0x4f, sign('✗'), sign('✓'), boxed(0.05, sign('✗')), all(frame(0.05), within(0.15, 0.15, 0.1, 0.1, sign('✓'))), boxed(0.04, cross(0.04)), boxed(0.09, cross(0.09)), all(ring(0.04), centred(0.45, cross(0.04))), all(ring(0.09), centred(0.45, cross(0.09))), all(ring(0.04), centred(0.7, line(0.04, [0, 1], [1, 0]))), all(ring(0.09), centred(0.7, line(0.09, [0, 1], [1, 0])))],
  [0x5a, sign('&'), sign('&'), sign('&'), sign('‽'), sign('‽'), sign('‽'), sign('‽')],
  [0x61, ...Array.from({ length: 8 }, (_, at) => sign('❧', 0, at % 2 === 1)), nought, ...signs(RINGED)],
  [0x75, ...signs(SOLID_RINGED)],
  [0x80, all(ring(0.06), centred(0.2, disc)), ring(0.06)],
  [0x85, all(line(0.08, [0.5, 0], [0.5, 1]), line(0.08, [0, 0.68], [1, 0.68])), all(line(0.14, [0.5, 0], [0.5, 1]), line(0.14, [0, 0.66], [1, 0.66])), ...Array.from({ length: 12 }, (_, at) => clock(at + 1.5))],
  [0x95, disc, disc, disc, disc, ring(0.03), ring(0.08), ring(0.16), ring(0.24), all(ring(0.05), centred(0.25, disc)), all(ring(0.08), centred(0.5, disc)), square, square, square, square, frame(0.03), frame(0.16), frame(0.2), frame(0.24), all(frame(0.06), centred(0.25, square)), all(frame(0.06), centred(0.35, square)), all(frame(0.06), centred(0.5, square)), all(frame(0.05), centred(0.6, frame(0.05)), centred(0.25, square)), diamond, diamond, diamond, diamond, diamondFrame(0.04), all(diamondFrame(0.05), centred(0.25, diamond)), all(diamondFrame(0.05), centred(0.35, diamond)), all(diamondFrame(0.05), centred(0.5, diamond)), all(diamondFrame(0.05), centred(0.45, diamondFrame(0.05))), diamond, diamond, diamond, diamond, diamondFrame(0.03), all(diamondFrame(0.04), centred(0.45, diamond))],
  [0xbe, square, diamond, polygon(5), polygon(5, -90), polygon(6, 0), polygon(6), polygon(8, 22.5), polygon(8), ...[0.03, 0.06, 0.08, 0.11, 0.14, 0.18, 0.24].map(plus), ...[0.03, 0.06, 0.09, 0.12, 0.15, 0.18, 0.22].map(cross), ...[0.03, 0.06, 0.09, 0.12, 0.15, 0.2].map((width) => asterisk(5, width)), ...[0.03, 0.06, 0.09, 0.12, 0.15, 0.2].map((width) => asterisk(6, width)), ...[0.03, 0.06, 0.09, 0.12, 0.15].map((width) => asterisk(8, width)), star(3, 0.15), star(3, 0.35), star(4, 0.25), star(4, 0.45), star(5, 0.3), star(5, 0.45), star(6, 0.35), star(6, 0.6), star(8, 0.45), star(8, 0.75), star(12, 0.5), star(12, 0.75)],
  [0xf5, sign('✵'), star(4, 0.45), star(4, 0.5), all(cross(0.03), within(0.42, 0, 0.42, 0.84, disc), within(0.42, 0.84, 0.42, 0, disc), within(0, 0.42, 0.84, 0.42, disc), within(0.84, 0.42, 0, 0.42, disc)), all(within(0.28, 0.5, 0.28, 0, asterisk(6, 0.05)), within(0, 0, 0.55, 0.52, asterisk(6, 0.05)), within(0.55, 0, 0, 0.52, asterisk(6, 0.05)))],
]);

const bar = (x0: number, y0: number, x1: number, y1: number) => line(0.06, [x0, y0], [x1, y1]);
const WINGDINGS3 = table([
  [0x21, ...EIGHT.map((degrees) => solidArrow(degrees, 0.16, 0.35)), all(within(0.18, 0, 0, 0, solidArrow(WEST, 0.16, 0.4)), bar(0, 0, 0, 1)), all(within(0, 0, 0.18, 0, solidArrow(EAST, 0.16, 0.4)), bar(1, 0, 1, 1)), all(within(0, 0, 0, 0.18, solidArrow(NORTH, 0.16, 0.4)), bar(0, 1, 1, 1)), all(within(0, 0.18, 0, 0, solidArrow(SOUTH, 0.16, 0.4)), bar(0, 0, 1, 0))],
  [0x31, all(within(0, 0, 0.4, 0, solidArrow(WEST, 0.16, 0.55)), within(0.4, 0, 0, 0, solidArrow(EAST, 0.16, 0.55))), all(within(0, 0.4, 0, 0, solidArrow(NORTH, 0.16, 0.55)), within(0, 0, 0, 0.4, solidArrow(SOUTH, 0.16, 0.55)))],
  [0x38, all(line(0.07, [0.35, 0.25], [1, 0.25], [1, 1]), within(0, 0, 0.6, 0.5, triangle(WEST))), all(line(0.07, [0.65, 0.25], [0, 0.25], [0, 1]), within(0.6, 0, 0, 0.5, triangle(EAST))), all(line(0.07, [0.35, 0.75], [1, 0.75], [1, 0]), within(0, 0.5, 0.6, 0, triangle(WEST))), all(line(0.07, [0.65, 0.75], [0, 0.75], [0, 0]), within(0.6, 0.5, 0, 0, triangle(EAST)))],
  [0x44, all(within(0, 0.55, 0, 0, solidArrow(WEST, 0.16, 0.35)), within(0, 0, 0, 0.55, solidArrow(EAST, 0.16, 0.35))), all(within(0, 0, 0.55, 0, solidArrow(SOUTH, 0.16, 0.35)), within(0.55, 0, 0, 0, solidArrow(NORTH, 0.16, 0.35)))],
  [0x48, ...[WEST, EAST].map((degrees) => all(within(0, 0.55, 0, 0, solidArrow(degrees, 0.16, 0.35)), within(0, 0, 0, 0.55, solidArrow(degrees, 0.16, 0.35)))), ...[NORTH, SOUTH].map((degrees) => all(within(0, 0, 0.55, 0, solidArrow(degrees, 0.16, 0.35)), within(0.55, 0, 0, 0, solidArrow(degrees, 0.16, 0.35))))],
  [0x5a, ...[WEST, EAST, WEST, EAST, WEST, EAST, WEST, EAST].map((degrees) => hollowArrow(degrees, 0.05))],
  [0x66, ...EIGHT.map((degrees) => arrow(degrees, 0.07)), all(within(0, 0, 0.4, 0, arrow(WEST, 0.07)), within(0.4, 0, 0, 0, arrow(EAST, 0.07))), all(within(0, 0.4, 0, 0, arrow(NORTH, 0.07)), within(0, 0, 0, 0.4, arrow(SOUTH, 0.07)))],
  [0x70, triangle(NORTH), triangle(SOUTH), triangleFrame(NORTH, 0.04), triangleFrame(SOUTH, 0.04), triangle(WEST), triangle(EAST), triangleFrame(WEST, 0.04), triangleFrame(EAST, 0.04), fill([0, 0], [1, 0], [0, 1]), fill([0, 0], [1, 0], [1, 1]), fill([0, 0], [1, 1], [0, 1]), fill([1, 0], [1, 1], [0, 1]), triangle(WEST), triangle(EAST), triangle(NORTH)],
  [0x80, triangle(SOUTH), triangle(NORTH), triangle(SOUTH), triangle(WEST), triangle(EAST), ...[WEST, EAST, NORTH, SOUTH].map((degrees) => fill(...fitted(turned([[0, 0.5], [1, 0], [0, -0.5], [0.35, 0]], degrees)))), ...[0.1, 0.15, 0.25, 0.35, 0.12, 0.3].flatMap((shaft) => EIGHT.slice(0, 4).map((degrees) => solidArrow(degrees, shaft, 0.4)))],
  [0xa1, ...EIGHT.slice(0, 4).map((degrees) => solidArrow(degrees, 0.4, 0.5)), solidArrow(WEST, 0.12, 0.35), solidArrow(EAST, 0.12, 0.35), solidArrow(WEST, 0.25, 0.35), solidArrow(EAST, 0.25, 0.35), solidArrow(WEST, 0.45, 0.35), solidArrow(EAST, 0.45, 0.35), solidArrow(WEST, 0.5, 0.35), square, square, square, square, solidArrow(EAST, 0.5, 0.3), solidArrow(WEST, 0.6, 0.3), solidArrow(EAST, 0.6, 0.3), fill([0, 0.5], [0.25, 0], [1, 0], [1, 1], [0.25, 1]), fill([1, 0.5], [0.75, 0], [0, 0], [0, 1], [0.75, 1])],
  [0xb5, ...EIGHT.slice(0, 4).map((degrees) => solidArrow(degrees, 0.5, 0.55))],
  [0xc5, ...EIGHT.slice(0, 4).map((degrees) => solidArrow(degrees, 0.55, 0.5))],
  [0xd1, ...[0.05, 0.12, 0.2].flatMap((width) => EIGHT.map((degrees) => arrow(degrees, width))), triangle(WEST), triangle(EAST), triangle(NORTH), triangle(SOUTH)],
]);

const twice = (degrees: number) => all(within(0, 0, 0.5, 0, triangle(degrees)), within(0.5, 0, 0, 0, triangle(degrees)));
const WEBDINGS = table([
  [0x30, square, all(frame(0.05), within(0, 0.86, 0, 0, square)), all(within(0.3, 0.3, 0, 0, frame(0.06)), within(0, 0, 0.3, 0.3, frame(0.06))), triangle(WEST), triangle(EAST), triangle(NORTH), triangle(SOUTH), twice(WEST), twice(EAST), all(within(0, 0, 0.9, 0, square), within(0.12, 0, 0, 0, twice(WEST))), all(within(0.9, 0, 0, 0, square), within(0, 0, 0.12, 0, twice(EAST))), all(within(0, 0, 0.64, 0, square), within(0.64, 0, 0, 0, square)), square, disc],
  [0x59, sign('❤')],
  [0x61, sign('✔')],
  [0x63, frame(0.05)],
  [0x67, square],
  [0x69, all(ring(0.06), within(0.4, 0.2, 0.4, 0.2, sign('i')))],
  [0x6e, disc],
  [0x72, cross(0.13), sign('?')],
  [0x78, all(ring(0.07), centred(0.7, line(0.07, [0, 1], [1, 0]))), all(ring(0.07), within(0.05, 0.45, 0.05, 0.45, square))],
  [0x7c, square],
  [0x98, sign('✯')],
  [0x9a, sign('✉'), sign('✉'), sign('✉')],
  [0xaf, sign('♫')],
  [0xea, triangleFrame(NORTH, 0.09)],
  [0xf1, sign('✈')],
]);

/** Symbol: the number's own character, which the PDF's Symbol font sets the same. */
const GREEK = new Map<number, string>();
for (const [code, text] of [
  [0x21, '!∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧ∆ΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_'],
  [0x61, 'αβχδεφγηιϕκλµνοπθρστυϖωξψζ{|}∼'],
  [0xa1, 'ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…|—↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑(|([|[{{{|'],
  [0xf1, '〉∫⌠|⌡)|)]|]}}}'],
] as const) [...text].forEach((character, at) => GREEK.set(code + at, character));

/** Width and ink box of the signs 0x20 to 0xff: 11 base-36 digits each, the width in 2048ths, the box in hundredths of an em from -0.5. */
const METRICS = {
  symbol:
    '0e81e1e1e1e0iy1p1c213b14k1j1e39390sg1g1c2q3b0v81h1e2p391be1h1b3n3b1891h1c3h3b0oz1g1c2j2p0iy1h0s293c0iy1g0s283c0sg1k1r2m2x0v81g1e2v2u0e81j0x1y1p0v81g202v260e81k1c1x1p0ft1c1c263c0sg1h1c2p3b0sg1p1e2h3b0sg1g1e2p3b0sg1h1c2k3b0sg1g1e2p3b0sg1j1c2m390sg1h1c2p3b0sg1h1c2p390sg1j1c2n3b0sg1h1c2p3b0ft1m1c1y2p0ft1k0x202p0v81g1e2v2u0v81g1r2v2g0v81g1e2v2u0p91h1c2j3b0v81g1e2v2u1531e1e3e3b11y1g1e35391531e1e3e390yt1e1e333b0yr1g1e313917f1h1e3f390yb1g1e30391531g1e3c390iy1g1e29390zw1h1c313c1531g1e3f391311e1e3b3b1el1g1e3u391531c1c3e391531h1c3b3b17p1g1e3j391661h1c3e3b0vn1g1e2v390xo1g1e2y390yr1g1e31391391e1e3b390oz1h0s2k2p17p1g1e3h3b10p1h1e35391981g1e3k390yr1e1e31390iy1m0u283b1d31v1e3b2s0iy1h0u253b11g1g1e36390sg1c0s2u0x0sg2p3u443y0zw1h1c332p0v81j0s2u3c0v81h0s2u2p0s41h1c2p3c0oz1h1c2k2p0tn1h0s2s3c0ne1c0s2k2p0yb1g0s2v2p0iq1h1c282p0yb1h0s302p0v81e1e2x2p0v81g1c2v3c0ws1j0s2y2n0tn1g1c2s2p0v81h1c2u2p0v81g1c2u2n0tn1h1c2q3c0v81j0s2u2p0yb1h1c312n0oz1g1c2j2n0ws1h1c2v2p14k1h1c3b2n1311h1c382p0s21h0s2p3c1311g0s392p0s41h0r2p3c0rb1n0s2h3c0be1m0s1r3c0rb1n0s2h3c0v81g1v2v2c0y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350y51j1e2y350za1e1e353b0e21j2h1y3b0v81g1e2v3509i0x1b2c3b14k1g1j3b2p0sg1e0s2s3c16u1m1e392y16u1s1c333016u1p1c362x16u1p1e36301na1g1c492s1k51h1c412s0yb1h1c2y3x1k51h1c412s0yb1h1c2y3x0mr1j2g2e3b0v81g1e2v350ne1j2h2g3b0v81g1e2v350v81j1h2s2q14k1j1j392p0s41h1c2s3c0q61j1n2k2p0v81g1h2v2p0v81g1e2v2u0v81g1m2v2m0v81g1m2v2m1kw1p1c3v1p0yb25122b481kw18204c2611g1g1c31351au1p1c3e3b1311g1c353b1981h1b3h3b1k51x0s3q2v17p1h1c3f3b17p1h1c3f3b1au1j1b3m3e17p1h1e3f2s17p1h1e3f2s14k1g1e3b2n14k1g0y3b2n14k1g163b2v14k1g1e3b2n14k1g0y3b2n14k1r1e312n14k1r16312v17p1h1e3f3b14k1h1c3b3918y1j1c3h3b18y1j1c3h3b1en1g263u391au1g133n3h0v81h192y3y0e81k1x1x2914k1g1e39260yb1g1e312n0yb1g1e312n1na1g1c492s1k51h1c412s0yb1h1c2y3x1k51h1c412s0yb1h1c2y3x0s41g1e2q3c0iq1h0v293c18y1j1c3h3b18y1j1c3h3b18q1g263h3914k1g133c3h0lu1h152m400lu1h151n400lu1h152m400lu1e152c400lu1e151k400lu1e152c400s41y152n400s41e1525400s41y152n400s41y1525400y51j1e2y350iq1g0v293c0fl1e13263y1312b153e401312b152k441311h152k400lu18152c400lu26152c400lu18152c400lu1g152g400lu29152g400lu1g152g400s41e1525400s41y152n400s41e1525400y51j1e2y35',
  wingdings:
    '1kw1e1e1e1e1mm1h1b463h1t41k1e4e3f2211k1e4t3k24g1h1e512u1eu1k1b3p3h1x81m1c4k3k0q21n1b2g3h1po1m1e463h1eq1m1e3n3f1sf1m1e4c3f1sf1m1e4c3f1un1m1e4f3f1un1m1e4f3m29z1m1e563m2a41m1e563f1qd1m1e483f24f1m1e4x3f13r1m1e353f13r1m1e353f1eq1m0u3n3f0vj1m1e2q3f0y91m1b2v3h1p01m1e463h1hx1h1b3u3m1pc1h1e46331hg1m1e3s3f1ep1m1e3n2c1eq1m1e3n3f1eq1m1e3n3f1ep1m1e3n3f1fr1h1e3u2x1fr1h1e3u2x0xf1m1c2u3m1941m193j3m12d1m1p313h12d1m1b31331hl1m1y3s311hl1m1y3s310v81m1b2p3j0v81m1b2p3j1eq1m1c3n3m1bz1h1b3n3h1bz1h1b3n3h1bz1h1b3n3h1r71m1b4e3h11k1m1b303h1cb1m133j3k1py1m1e493p1ej1m1e3n3f1e31m1g3m3f1101m1e303f1a91m1e3f3f16h1m1e393f16h1m1e393f1541m1e363f13g1m1n33351971m1e3e3f1ed1m1e3n3f1eq1m1e3n3f1ey1m1b3n3h1ep1m1e3n3f1ts1m0u4e3h1nz1m0s443f1iu1m183v3k1q11m1e483f1hj1m0s3s3m1h31m0u3s3h1ht1m1k3u3f1mb1m0u413h1gu1m1b3s3h1qd1m0y483h1ol1m1j443918d1m1b3c3h1nq1m134e3020b1k0x4v3h16h1m1k39381i71m1e3u3f16h1m1k39381ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f0q11m1u2g3016h1m18393k1k41m183x3k1ep1m1e3n3f0wv1m1u2s301ob1m1e443f1ob1m1e443f1ep1m1e3n3f1eq1m1g3n3e1eq1m1g3n3e0u61h2k2s3k0u61h2k2s3k0sg1k1e2m3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1kw1h1e432v1kw1h1e432v1kw1h1e432v1kw1h1e432v1kw1g1e442v1kw1g1e442v1kw1g1e442v1kw1g1e442v0ht1m26212m0q11m1y2g2u0ht1m26212m1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1i71m1e3u3f0q11m1y2g2u1ep1m1e3n3f1ep1r1v3j3f1ep1m1e3n3f1ep1n1k3m3f1ep1r1e3j3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1v1m3e361ep1m1e3n3f1ep1m1e3n3f1ep1k1k3p3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m153n3m1ep1m153n3m1ep1m153n3m1ep1m153n3m1nm1m1e433f1nm1m1e433f1nm1m1e433f1nm1m1e433f1kw1g0u443j1kw1e0s463m1kw1g0v443j1kw1g0v443j1kw1g0v443j1kw1g0v443j1kw1g0v443j1kw1g0v443j1kw1g0v443j1kw1g0v443j1za1m1e4n3f1za1m1e4n3f1971m1e3e3f1971m1e3e3f1ep1m1n3n3f1ep1m1e3n361ep1m1e3m3f1ep1n1e3n3f1ep1m1g3n3f1ep1m1e3n3c1jq1m1e3x3f1jq1m1e3x3f1ep1m153n3f1ep1m1e3n3n1851m1j3c391851m1j3c391851m1j3c391851m1j3c391oq1m1e443f1oq1m1e443f1ep1m0v3n3f1ep1m1e3n3x1dn1m1e3m3e1dn1m1e3m3e1dn1m1e3m3e1dn1m1e3m3e1ep1m1j3n391ep1m1j3n391a41n1e3e3f1a41n1e3e3f1ob1m1j44391a41n0x3e3f18h1m1p3c3f18h1m1p3c3f18h1m1e3c3518h1m1e3c350rf1j1y2m2u0lx1j1y2c2u1051k1s303318p1k1p3h3j1eq1m1e3n3f1eq1m1e3u3j1mv1j1e463h',
  wingdings2:
    '1kw1e1e1e1e1mm1h1b463h1m21h1b443h1ll1h1b443h1ly1h1b443h1t41k1e4e3f1kt1k1g403e1po1m1e463h0rh1n1b2h3h13r1m1e352v13r1m1e352v1eq1m0u3n2y13r1m1e352v13r1m1e352v1eq1m0u3n2y13r1m1e353f13r1m1e353f1eq1m0u3n3f13r1m1e333f13r1m1b303h1sg1m1e4c3f1qe1m1e483f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1sg1m1e4c3f1oa1h1e443h1oa1h1e443h12d1m1p313h12d1m1b31331hu1m203u2x1hu1m203u2x1hu1m203u2x1hu1m203u2x1hk1m1y3s351hk1m1y3s351hk1m1y3s351hk1m1y3s350t31n1b2k3j0t31n1b2k3j0t31n1b2k3j0t31n1b2k3j0wq1m1b2s3j0wq1m1b2s3j0wq1m1b2s3j0wq1m1b2s3j1eq1m1c3n3m10p1k1u303517k1k1r3f3j1eq1m1e3n3f1eq1m1e3u3j1eq1m1e3n3f1eq1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1pu1m134j311bz1g1b3p3h1701h1b3h3h17v1h1b3j3h0rc1h1e2m3m0sr1g1e2q3m0o01e1e2j3m0sa1g1e2q3m1kw1e1e462v1kw1e1e462v1kw1e1e462v1kw1e1e462v1kw1h1e432v1kw1h1e432v1kw1h1e432v1kw1h1e432v1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f1eq1m1e3n3f0sg1k1e2m3f1gr1m1b3q3h1gr1m1b3q3h14d1m1b363h14d1m1b363h1ah1m0x3f3q1101m1e303f13r1m1e353f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1kw1e0s463m1kw1e0s463m0f21m291x2k0kk1m23262p0vj1m1u2q2y1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f0f21m291x2k0kk1m23262p0vj1m1u2q2y1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f0hc1m26212m0l81m23282p0p31m202e2s14l1m1m36361k41m183x3k1k41m183x3k1k41m183x3k1k41m183x3k1k41m183x3k0f21m261x2m0ht1m23212p0kk1m20262s0vj1m1m2q3616h1m18393k16h1m18393k0u51m1e2n3f0u51m1e2n3f1ep1m2e3n3f1ep1m1e3n2g1ep1x1n3c351ep1m1e3n3f1ep1n1k3m3f1ep1n1e3m381ep1m1j3n3b1ep1r1e3j3f1ep1p1g3k3c1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1v1m3e361ep1u1m3f381ep1s1k3h381ep1s1k3h391ep1r1j3j391ep1p1h3k3b1ep1n1g3m3c1ep1n1j3m3f1ep1m1j3n3f1ep1m1h3n3f1ep1m1h3n3f1ep1m1g3n3f1ep1k1e3p3f1ep1p1e3k3f1ep1p1e3k3f1ep1n1e3m3f1ep1n1e3m3f1ep1n1e3m3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1r1v3j3f1ep1r1v3j3f1ep1m1e3n3f1ep1m1e3n3f1ep1n1k3m3f1ep1n1k3m3f1ep1r1e3j3f1ep1r1e3j3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1r1v3j3f1ep1m1e3n3f1ep1n1k3m3f1ep1r1e3j3f1ep1m1e3n3f1ep1m1e3n3f1ep1v1n3e3615k1m1m38381ep1m1e3n3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f',
  wingdings3:
    '1kw1e1e1e1e1ep1m1v3n2x1ep1m1v3n2x0vj1n1e2p3f0vj1n1e2p3f1441m1p35381441m1p35381441m1k35331441m1k35331ep1m1v3n2x1ep1m1v3n2x0vj1n1e2p3f0vj1n1e2p3f1al1m1e3h3f1al1m1e3h3f0vj1n1e2p3f0vj1n1e2p3f0vj1m1v3n2x0vj1n1e2p3f0vj1m1v3n2x0vj1m1v3n2x0vj1n1e2p3f0vj1n1e2p3f0vj1m1e3j3f0vj1m1v3n3f0vj1m1v3n3f1ep1m1e3n2x1ep1m1e3n2x14f1n1e363f14f1k1e353f14f1n1e363f14f1k1e353f1ju1m1v3x3f1ju1m1v3x3f1ep1m1v3n3f1ep1m1v3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1po1m28463f1ep1m283n3f1cn1m1k3k380uy1j0x2s1e0uz1e0x2x1e1a41n1e3e3f1a41n1e3e3f1hm1m1e3s391hm1m1e3s391hm1m1e3s391hm1m1e3s391hg1m1j3s391hg1m1j3s391hg1m1j3s391hg1m1j3s391hm1m1e3s391hm1m1e3s391hn1m1j3s3e1hn1m1j3s3e1ep1m1u3n301ep1m1u3n300y81n1e2u3f0y81n1e2u3f1441m1m35351441m1m35351441m1n35381441m1n35381ep1m1u3n300y81n1e2u3f1jp1k1e3y3f1jp1k1e3y3f1jp1k1e3y3f1jp1k1e3y3f1e11k183m3k1e11m183n3k1e11k183m3k1e11m183n3k1e11m1e3n3f1e11k1e3m3f1e11m1e3n3f1e11k1e3m3f0u51m1e2n3f0u51m1e2n3f1ep1m2e3n3f0sg1k1e2m3f1ep1m1e3n2g1ep1r1v3j3f1ep1r1e3j2x1ep1r1j3b3b1ep1y1j3j3b1971m1e3e3f1971m1e3e3f1ep1m1n3n3f1ep1m1e3n361ep1m233n2p1ep1m233n2p0lx1n1e283f0lx1n1e283f1ep1m1y3n2u1ep1m1y3n2u0rf1n1e2h3f0rf1n1e2h3f1ep1m1u3n2y1ep1m1u3n2y0ww1n1e2q3f0ww1n1e2q3f1ep1m1k3n381ep1m1k3n3817v1n1e3b3f17v1n1e3b3f1ep1m213n2q1ep1m213n2q0oo1n1e2c3f0oo1n1e2c3f1ep1m1p3n331ep1m1p3n3312d1n1e303f12d1n1e303f1ep1m1e3n3f1ep1m1e3n3f1g31n1e3p3f1g31n1e3p3f1ep1m1u3n2y1ep1m1u3n2y1ep1m1u3n2y1ep1m1u3n2y1ep1m1u3n2y1ep1m1u3n2y1ep1m1u3n2y0lx1j232c2p0gg1j23232p0dp1j231y2p0ay1j231u2p1ep1m1u3n2y1ep1m1u3n2y1ep1m1u3n2y1ep1m1u3n2y1ep1m1u3n2y0u51m1p2n330u51m1p2n3312d1n21303312d1n1p302q1981m1u3e2y1981m1u3e2y0ww1n1j2q3b0ww1n1j2q3b0p01m1e2e3f0p01m1e2e3f1ep1m253n2x1ep1m1v3n2n0sb1m1e2k3f0sb1m1e2k3f1ep1m213n301ep1m1s3n2q1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1e3n3f1ep1m1u3n361ep1m1u3n361ep1m1n3n2y1ep1m1n3n2y0zv1m1e2x3f0zv1m1e2x3f0zv1m1e2x3f0zv1m1e2x3f1ih1m1e3u3f1ih1m1e3u3f1ep1m163n3f1ep1m1e3n3m16s1m1k393816s1m1k393816s1m1k393816s1m1k39381m81m1e413f1m81m1e413f1ep1m103n3f1ep1m1e3n3s1aw1m1h3h3c1aw1m1h3h3c1aw1m1h3h3c1aw1m1h3h3c1r91m1e493f1r91m1e493f1ep1m0s3n3f1ep1m1c3n401gd1m1b3q3f1gd1m1b3q3f1gd1m1e3q3j1gd1m1e3q3j0f31m1n252q0f31c1n1x2q0ya1p0s2q1c0ya1p312q3m0la1m1c2g310la1e1c28310ya1e0s311n0ya1e2q313m0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f0sg1k1e2m3f',
  webdings:
    '0sg1e1e1e1e1kw1u133q3c1kw1c0v483k1kw1n133x3c1kw1x213m2q1kc1k1c3y3f1kw26153c3f1kw26123e3e1kw1k1c44311kw1g1c40311kw1e1e463c1kw1e1e463k1kw1m1c3y2p1kw21123e3e1kw1e0u463n1kw1e0u463n1kw23153h1h1kw1r153u311kw1r153u311kw231e2y351kw2g1e3b351kw1u1u3k2p1kw1u1n3k2j1kw1r1b3m311kw1y1b3u311kw1s1b3u311kw1s1b3u311kw281b3b311kw201g3k311kw201g3k311kw1n1e3x2v1kw1m10403f1kw1k15403c1kw1e0u463e1kw1e0u463c1kw1e0u463f1kw1e0u463f1kw1e0u463f1kw1e0u463e1kw1e0u46361kw1e0u463f1kw1e0u46391kw1e0u463h1kw1e0u462v1kw2312393e1kw1e0u46351kw1m1m3y2y1kw23153f3c1kw1e0u463f1kw1e0u463f1kw1e0u462g1kw1e0u463c1kw1e0u463k1kw1g1246351kw1s123u330uk1k192n390uk1k192n391kw1r133v351kw1s133q351kw1g1944331kw1e0u463n1kw1g1944331kw1e1b463e1kw1e0v463h1kw1k1840391kw231h3b2s1kw1r1e3u2q1kw1e0u463n1kw1s163s381kw1r1e3p3e1kw1s1e3s3f1kw1e0u463n1kw1m1e3x391kw1n133x3c1kw1k1y402v1kw1m1c3y331kw1k10403f0vs1s0y2k3f1kw1e0u463n1kw1k1e40281kw1v1e3v3c1kw1v1e3n3b1kw1v193q331kw20123k3f1kw1e0u46331kw1e0u463c1kw1y1e3m361kw2c18383c1kw1n133x3c1kw1n133x3c1kw1n133x3c1kw1e1b463f1kw2p0u2v3n1kw1e1b463f1kw1m123y3f0sg1k1e2m331kw2e13363e1kw2e13363e1kw2c1b38361kw2g1b35351kw1s133q3c1kw1x133n3f1kw1s103s3f1kw1r163s391kw1p123x3f1kw25163b3e1kw1e1e462c1kw1n1g3x311kw1m1b3x3b1xg1j1c4n251kw1x1e3u2p1kw1v1e3p301kw21133c3e1kw21163f3b1kw1k18402k1kw1m1e3y301kw1k1b40381kw200x383h1kw1p1m3v2q1kw1m1e3y3f1kw1n1c3x3j1kw1n133x3h1kw1e13462y1kw1m133x2y1kw1n13403c1kw1x153n3c1kw1x153n3c1kw1x153n3c1kw1p1e3v361kw1k1e402s1kw1n133v3c1kw1n133v3c1kw1m153y391kw1u123q3f1kw1u123q3f1kw1k1c402g1kw1m103y3f1kw1k1e402k1kw1k1e40381kw1m1c3y2s1kw1m1c40311kw1n133v3c1kw1m1640391kw1u1c3j3c1kw1k1e403f1kw281e3c3f1kw1x183n361kw1u1b3q361kw1n1e3x3b1kw1x1c3p301kw1g19443f1kw1s1e3s3h1kw1k1c403b1kw1p1e3v2y1kw1g1e463m1kw1k1e403n1291p0x2y3m1291p0x2y3m1kw1v1e3q361by1h1e3n3h0te1j1e2p3k1kw1e0v462n1kw1m1e3y3b1kw1v193p391kw1g16433c0od1p192b380yg1k192y381kw1s1e3u2k1kw250x3h3m1kw1v1e3p3h1kw1s1e3s3811p1u1e2s2v1kw1n1e3x3c1kw1u1e3q3b1kw1p103s3f1kw20103j3c1kw1x103x3c1kw1r1p3u2p1kw1n183x351kw1n183x361kw1p153v1y1kw231u3h381kw1y1u3s381kw1r2e3u391kw1r1p3u391kw1r2e3u361kw1r1p3u361kw1r1p3u361kw1r1m3u361kw1r183u361kw1m1u3y381kw1r183u2c1kw291u3c381kw2c15383c1kw1m1b3x361kw1n163x2x1kw1k1c40331kw1y1c3c361kw1s1b3n331kw1n1b3x351kw1n133x3c1kw1s103p3f1kw1p1e3v3c1kw25183b3b1kw1k19402v1kw1v103p1u1kw1v2n3p3f1kw381c40351kw1k1c2c351kw1p103u3f1kw1y133j2s1kw1x133h311kw1n1r3v2h1kw1r1e3u331kw1s193f361kw1g1n432u1kw1g1n432u1kw280v3c3k1kw280v3c3k21h1e1g50381kw1g0x443k1kw1g0x443k1kw1g0x443k1kw1s123y3e',
};

export interface SymbolFont {
  /** Windows ascent and descent, per em. */
  ascent: number;
  descent: number;
  width(code: number): number | undefined;
  draw(code: number, face: Face, sets: Face[]): SignPart[];
}

const middled = (text: string, face: Face, width: number): SignPart => {
  const natural = face.drawnWidth(text, 1);
  return { text, face, x: (width - natural) / 2, y: 0, size: 1, width: natural };
};

const font = (ascent: number, descent: number, metrics: string, recipes: Map<number, Recipe> | null): SymbolFont => {
  const read = (code: number) => {
    const at = (code - 0xf020) * 11;
    if (at < 0 || at + 11 > metrics.length) return undefined;
    const number = (from: number, length: number) => parseInt(metrics.slice(at + from, at + from + length), 36);
    return { width: number(0, 3) / 2048, box: [3, 5, 7, 9].map((from) => (number(from, 2) - 50) / 100) as Box };
  };
  return {
    ascent: ascent / 2048,
    descent: descent / 2048,
    width: (code) => read(code)?.width,
    draw: (code, face, sets) => {
      const known = read(code);
      if (!known) return [];
      const { width, box } = known;
      if (!recipes) {
        const character = GREEK.get(code - 0xf000);
        const from = character && [sets[0], face].find((set) => set.has(character.codePointAt(0)!));
        // Ordinary characters, standing in for pieces of tall brackets, keep their shape.
        if (character && from) return from === face ? [middled(character, face, width)] : [{ text: character, face: from, x: 0, y: 0, size: 1, width }];
      }
      const parts = recipes?.get(code - 0xf000)?.(box, { face, sets }) ?? [];
      return parts.length > 0 ? parts : [middled('•', face, width)];
    },
  };
};

const FONTS: Record<string, SymbolFont> = {
  symbol: font(2059, 450, METRICS.symbol, null),
  wingdings: font(1841, 432, METRICS.wingdings, WINGDINGS),
  'wingdings 2': font(1727, 432, METRICS.wingdings2, WINGDINGS2),
  'wingdings 3': font(1900, 432, METRICS.wingdings3, WINGDINGS3),
  webdings: font(1638, 410, METRICS.webdings, WEBDINGS),
};

export function symbolFont(name: string | undefined): SymbolFont | undefined {
  const key = (name ?? '').trim().toLowerCase();
  return Object.hasOwn(FONTS, key) ? FONTS[key] : undefined;
}

/** What Windows' Latin code page has at 0x80 to 0x9f. */
const LATIN = '€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008dŽ\u008f\u0090‘’“”•–—˜™š›œ\u009džŸ';

/** The number of a character typed in a symbol font, in the private area; undefined for one no such font has. */
export function symbolCode(code: number, name: string | undefined): number | undefined {
  if (code >= 0xf020 && code <= 0xf0ff) return code;
  if (code > 0x20 && code <= 0xff) return code === 0xa0 ? undefined : 0xf000 + code;
  const latin = LATIN.indexOf(String.fromCodePoint(code));
  // Symbol has nothing at those numbers.
  return latin < 0 || /^\s*symbol\s*$/i.test(name ?? '') ? undefined : 0xf080 + latin;
}
