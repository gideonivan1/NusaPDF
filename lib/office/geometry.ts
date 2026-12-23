/**
 * DrawingML shapes: reading a shape's geometry, its outline, the rectangle its
 * text keeps to, and the arrowheads of its line. Word and PowerPoint share the
 * preset definitions, so both engines draw from here.
 */

import { attr, child, children, localName, num, path } from './docx-to-pdf/xml';

export type PathCommand =
  | { op: 'M' | 'L'; x: number; y: number }
  | { op: 'C'; x1: number; y1: number; x2: number; y2: number; x: number; y: number }
  | { op: 'A'; wR: number; hR: number; stAng: number; swAng: number }
  | { op: 'Z' };

export interface CustomPath {
  w: number;
  h: number;
  fill: boolean;
  stroke: boolean;
  commands: PathCommand[];
}

export type Geometry = { preset: string; adjust: Record<string, number> } | { custom: CustomPath[] };

/** Where a shape's box lies, before its flips and its turn. */
export interface Frame {
  x: number;
  y: number;
  w: number;
  h: number;
  rot: number;
  flipH: boolean;
  flipV: boolean;
}

/**
 * A shape's geometry as written. Freeform paths may name guides instead of
 * numbers; those are not worked out, and the shape is left to the caller.
 */
export function readGeometry(spPr: Element | undefined): Geometry | undefined {
  const preset = child(spPr, 'prstGeom');
  if (preset) {
    const adjust: Record<string, number> = {};
    for (const guide of children(path(preset, 'avLst'), 'gd')) {
      const formula = attr(guide, 'fmla') ?? '';
      const match = /^val\s+(-?\d+)/.exec(formula);
      const name = attr(guide, 'name');
      if (match && name) adjust[name] = Number(match[1]);
    }
    return { preset: attr(preset, 'prst') ?? 'rect', adjust };
  }
  const custom = child(spPr, 'custGeom');
  if (custom) {
    const paths: CustomPath[] = [];
    for (const node of children(path(custom, 'pathLst'), 'path')) {
      const point = (element: Element | undefined) => ({ x: num(attr(element, 'x')) ?? NaN, y: num(attr(element, 'y')) ?? NaN });
      const commands: PathCommand[] = [];
      for (const step of children(node)) {
        const points = children(step, 'pt').map(point);
        if (points.some(({ x, y }) => Number.isNaN(x + y))) return undefined;
        switch (localName(step)) {
          case 'moveTo':
            if (points.length === 1) commands.push({ op: 'M', ...points[0] });
            break;
          case 'lnTo':
            if (points.length === 1) commands.push({ op: 'L', ...points[0] });
            break;
          case 'cubicBezTo':
            if (points.length === 3) commands.push({ op: 'C', x1: points[0].x, y1: points[0].y, x2: points[1].x, y2: points[1].y, x: points[2].x, y: points[2].y });
            break;
          case 'quadBezTo':
            // Kept as a cubic with both handles on the quadratic's control point.
            if (points.length === 2) commands.push({ op: 'C', x1: points[0].x, y1: points[0].y, x2: points[0].x, y2: points[0].y, x: points[1].x, y: points[1].y });
            break;
          case 'arcTo':
            commands.push({
              op: 'A',
              wR: num(attr(step, 'wR')) ?? 0,
              hR: num(attr(step, 'hR')) ?? 0,
              stAng: (num(attr(step, 'stAng')) ?? 0) / 60000,
              swAng: (num(attr(step, 'swAng')) ?? 0) / 60000,
            });
            break;
          case 'close':
            commands.push({ op: 'Z' });
            break;
        }
      }
      paths.push({
        w: num(attr(node, 'w')) ?? 0,
        h: num(attr(node, 'h')) ?? 0,
        fill: attr(node, 'fill') !== 'none',
        stroke: attr(node, 'stroke') !== '0' && attr(node, 'stroke') !== 'false',
        commands,
      });
    }
    return { custom: paths };
  }
  return undefined;
}

export type Point = { x: number; y: number };
export type Segment = { op: 'M' | 'L'; p: Point } | { op: 'C'; c1: Point; c2: Point; p: Point } | { op: 'Z' };

/** Quarter-ellipse arcs as Béziers: kappa. */
const K = 0.5522847498;

export function ellipse(cx: number, cy: number, rx: number, ry: number): Segment[] {
  return [
    { op: 'M', p: { x: cx + rx, y: cy } },
    { op: 'C', c1: { x: cx + rx, y: cy + ry * K }, c2: { x: cx + rx * K, y: cy + ry }, p: { x: cx, y: cy + ry } },
    { op: 'C', c1: { x: cx - rx * K, y: cy + ry }, c2: { x: cx - rx, y: cy + ry * K }, p: { x: cx - rx, y: cy } },
    { op: 'C', c1: { x: cx - rx, y: cy - ry * K }, c2: { x: cx - rx * K, y: cy - ry }, p: { x: cx, y: cy - ry } },
    { op: 'C', c1: { x: cx + rx * K, y: cy - ry }, c2: { x: cx + rx, y: cy - ry * K }, p: { x: cx + rx, y: cy } },
    { op: 'Z' },
  ];
}

function polygon(points: [number, number][], closed = true): Segment[] {
  const out: Segment[] = points.map(([x, y], index) => ({ op: index === 0 ? 'M' : 'L', p: { x, y } }) as Segment);
  if (closed) out.push({ op: 'Z' });
  return out;
}

/** Béziers one after another: a start, then two handles and an end for each. */
function curve(points: [number, number][]): Segment[] {
  const at = (index: number): Point => ({ x: points[index][0], y: points[index][1] });
  const out: Segment[] = [{ op: 'M', p: at(0) }];
  for (let index = 1; index + 2 < points.length; index += 3) out.push({ op: 'C', c1: at(index), c2: at(index + 1), p: at(index + 2) });
  return out;
}

function roundRect(w: number, h: number, r: number): Segment[] {
  const radius = Math.max(0, Math.min(r, w / 2, h / 2));
  const k = radius * (1 - K);
  return [
    { op: 'M', p: { x: radius, y: 0 } },
    { op: 'L', p: { x: w - radius, y: 0 } },
    { op: 'C', c1: { x: w - k, y: 0 }, c2: { x: w, y: k }, p: { x: w, y: radius } },
    { op: 'L', p: { x: w, y: h - radius } },
    { op: 'C', c1: { x: w, y: h - k }, c2: { x: w - k, y: h }, p: { x: w - radius, y: h } },
    { op: 'L', p: { x: radius, y: h } },
    { op: 'C', c1: { x: k, y: h }, c2: { x: 0, y: h - k }, p: { x: 0, y: h - radius } },
    { op: 'L', p: { x: 0, y: radius } },
    { op: 'C', c1: { x: 0, y: k }, c2: { x: k, y: 0 }, p: { x: radius, y: 0 } },
    { op: 'Z' },
  ];
}

/** An arc of an ellipse as Béziers, from the current point (DrawingML arcTo). */
function arc(from: Point, wR: number, hR: number, stAng: number, swAng: number): Segment[] {
  const toRad = Math.PI / 180;
  // DrawingML angles are visual; turn them into the ellipse's parameter.
  const param = (angle: number) => Math.atan2(Math.sin(angle * toRad) * wR, Math.cos(angle * toRad) * hR);
  const start = param(stAng);
  const end = start + swAng * toRad;
  const cx = from.x - wR * Math.cos(start);
  const cy = from.y - hR * Math.sin(start);
  const pieces = Math.max(1, Math.ceil(Math.abs(end - start) / (Math.PI / 2)));
  const step = (end - start) / pieces;
  const out: Segment[] = [];
  for (let index = 0; index < pieces; index++) {
    const a = start + step * index;
    const b = a + step;
    const t = (4 / 3) * Math.tan(step / 4);
    const p1 = { x: cx + wR * Math.cos(a), y: cy + hR * Math.sin(a) };
    const p2 = { x: cx + wR * Math.cos(b), y: cy + hR * Math.sin(b) };
    out.push({
      op: 'C',
      c1: { x: p1.x - t * wR * Math.sin(a), y: p1.y + t * hR * Math.cos(a) },
      c2: { x: p2.x + t * wR * Math.sin(b), y: p2.y - t * hR * Math.cos(b) },
      p: p2,
    });
  }
  return out;
}

/** A part of a shape's outline; an open one is only drawn, never filled. */
export interface Outline {
  segments: Segment[];
  open: boolean;
}

/** A shape's outline in its own box (0,0)–(w,h). */
export function outline(geometry: Geometry, w: number, h: number): Outline[] {
  if ('custom' in geometry) {
    return geometry.custom.map((custom) => {
      const sx = custom.w > 0 ? w / custom.w : 1;
      const sy = custom.h > 0 ? h / custom.h : 1;
      const segments: Segment[] = [];
      let current: Point = { x: 0, y: 0 };
      let closed = false;
      for (const command of custom.commands) {
        if (command.op === 'M' || command.op === 'L') {
          current = { x: command.x * sx, y: command.y * sy };
          segments.push({ op: command.op, p: current });
        } else if (command.op === 'C') {
          current = { x: command.x * sx, y: command.y * sy };
          segments.push({ op: 'C', c1: { x: command.x1 * sx, y: command.y1 * sy }, c2: { x: command.x2 * sx, y: command.y2 * sy }, p: current });
        } else if (command.op === 'A') {
          const pieces = arc(current, command.wR * sx, command.hR * sy, command.stAng, command.swAng);
          segments.push(...pieces);
          const last = pieces[pieces.length - 1];
          if (last && last.op !== 'Z') current = last.p;
        } else {
          segments.push({ op: 'Z' });
          closed = true;
        }
      }
      return { segments, open: !closed && !custom.fill };
    });
  }

  const a = (name: string, fallback: number) => (geometry.adjust[name] ?? fallback) / 100000;
  const m = Math.min(w, h);
  const closed = (segments: Segment[]): Outline[] => [{ segments, open: false }];
  const strokes = (...lines: [number, number][][]): Outline[] => lines.map((points) => ({ segments: polygon(points, false), open: true }));
  switch (geometry.preset) {
    case 'line':
    case 'straightConnector1':
      return [{ segments: polygon([[0, 0], [w, h]], false), open: true }];
    case 'bentConnector2':
      return [{ segments: polygon([[0, 0], [w, 0], [w, h]], false), open: true }];
    case 'bentConnector3': {
      const x = w * a('adj1', 50000);
      return [{ segments: polygon([[0, 0], [x, 0], [x, h], [w, h]], false), open: true }];
    }
    case 'bentConnector4': {
      const x = w * a('adj1', 50000);
      const y = h * a('adj2', 50000);
      return [{ segments: polygon([[0, 0], [x, 0], [x, y], [w, y], [w, h]], false), open: true }];
    }
    case 'bentConnector5': {
      const x1 = w * a('adj1', 50000);
      const y = h * a('adj2', 50000);
      const x2 = w * a('adj3', 50000);
      return strokes([[0, 0], [x1, 0], [x1, y], [x2, y], [x2, h], [w, h]]);
    }
    case 'curvedConnector2':
      return [{ segments: curve([[0, 0], [w / 2, 0], [w, h / 2], [w, h]]), open: true }];
    case 'curvedConnector3': {
      const x = w * a('adj1', 50000);
      return [{ segments: curve([[0, 0], [x / 2, 0], [x, h / 4], [x, h / 2], [x, (h * 3) / 4], [(w + x) / 2, h], [w, h]]), open: true }];
    }
    case 'curvedConnector4': {
      const x = w * a('adj1', 50000);
      const y = h * a('adj2', 50000);
      const mid = (x + w) / 2;
      return [
        {
          segments: curve([
            [0, 0], [x / 2, 0], [x, y / 4], [x, y / 2],
            [x, (y * 3) / 4], [(x + mid) / 2, y], [mid, y],
            [(mid + w) / 2, y], [w, (y + h) / 2], [w, h],
          ]),
          open: true,
        },
      ];
    }
    case 'curvedConnector5': {
      const x1 = w * a('adj1', 50000);
      const y = h * a('adj2', 50000);
      const x2 = w * a('adj3', 50000);
      const mid = (x1 + x2) / 2;
      const low = (y + h) / 2;
      return [
        {
          segments: curve([
            [0, 0], [x1 / 2, 0], [x1, y / 4], [x1, y / 2],
            [x1, (y * 3) / 4], [(x1 + mid) / 2, y], [mid, y],
            [(mid + x2) / 2, y], [x2, (y + low) / 2], [x2, low],
            [x2, (low + h) / 2], [(x2 + w) / 2, h], [w, h],
          ]),
          open: true,
        },
      ];
    }
    case 'ellipse':
    case 'flowChartConnector':
      return closed(ellipse(w / 2, h / 2, w / 2, h / 2));
    case 'roundRect':
      return closed(roundRect(w, h, m * a('adj', 16667)));
    case 'flowChartAlternateProcess':
      return closed(roundRect(w, h, m * 0.1667));
    case 'flowChartTerminator': {
      const r = (w * 3475) / 21600;
      return closed([
        ...polygon([[r, 0], [w - r, 0]], false),
        ...arc({ x: w - r, y: 0 }, r, h / 2, 270, 180),
        { op: 'L', p: { x: r, y: h } },
        ...arc({ x: r, y: h }, r, h / 2, 90, 180),
        { op: 'Z' },
      ]);
    }
    case 'flowChartDocument':
      return closed([
        ...polygon([[0, 0], [w, 0]], false),
        { op: 'L', p: { x: w, y: (h * 17322) / 21600 } },
        ...curve([[w, (h * 17322) / 21600], [w / 2, (h * 17322) / 21600], [w / 2, (h * 23922) / 21600], [0, (h * 20172) / 21600]]).slice(1),
        { op: 'Z' },
      ]);
    case 'flowChartMultidocument': {
      const at = (x: number, y: number): [number, number] => [(w * x) / 21600, (h * y) / 21600];
      const sheet = (points: [number, number][]) => points.map(([x, y]) => at(x, y));
      const front: Segment[] = [...curve([at(0, 20782), at(9298, 23542), at(9298, 18022), at(18595, 18022)]), ...polygon([at(18595, 3675), at(0, 3675)]).map((segment) => (segment.op === 'M' ? { ...segment, op: 'L' as const } : segment))];
      return [
        ...closed(polygon(sheet([[2972, 1815], [2972, 0], [21600, 0], [21600, 14392], [20000, 14467], [20000, 16252], [18595, 16352], [18595, 3675], [1532, 3675], [1532, 1815]]))),
        ...closed(front),
        ...strokes(sheet([[1532, 3675], [1532, 1815], [20000, 1815], [20000, 16252]])),
      ];
    }
    case 'flowChartPredefinedProcess':
      return [...closed(polygon([[0, 0], [w, 0], [w, h], [0, h]])), ...strokes([[w / 8, 0], [w / 8, h]], [[(w * 7) / 8, 0], [(w * 7) / 8, h]])];
    case 'flowChartInternalStorage':
      return [...closed(polygon([[0, 0], [w, 0], [w, h], [0, h]])), ...strokes([[w / 8, 0], [w / 8, h]], [[0, h / 8], [w, h / 8]])];
    case 'flowChartManualOperation':
      return closed(polygon([[0, 0], [w, 0], [(w * 4) / 5, h], [w / 5, h]]));
    case 'flowChartManualInput':
      return closed(polygon([[0, h / 5], [w, 0], [w, h], [0, h]]));
    case 'flowChartPreparation':
      return closed(polygon([[0, h / 2], [w / 5, 0], [(w * 4) / 5, 0], [w, h / 2], [(w * 4) / 5, h], [w / 5, h]]));
    case 'flowChartMerge':
      return closed(polygon([[0, 0], [w, 0], [w / 2, h]]));
    case 'flowChartExtract':
      return closed(polygon([[0, h], [w / 2, 0], [w, h]]));
    case 'flowChartOffpageConnector':
      return closed(polygon([[0, 0], [w, 0], [w, (h * 4) / 5], [w / 2, h], [0, (h * 4) / 5]]));
    case 'flowChartPunchedCard':
      return closed(polygon([[0, h / 5], [w / 5, 0], [w, 0], [w, h], [0, h]]));
    case 'flowChartSort':
      return [...closed(polygon([[0, h / 2], [w / 2, 0], [w, h / 2], [w / 2, h]])), ...strokes([[0, h / 2], [w, h / 2]])];
    case 'flowChartCollate':
      return closed(polygon([[0, 0], [w, 0], [w / 2, h / 2], [w, h], [0, h], [w / 2, h / 2]]));
    case 'flowChartOr':
      return [...closed(ellipse(w / 2, h / 2, w / 2, h / 2)), ...strokes([[w / 2, 0], [w / 2, h]], [[0, h / 2], [w, h / 2]])];
    case 'flowChartSummingJunction': {
      const x = (w / 2) * (1 - Math.SQRT1_2);
      const y = (h / 2) * (1 - Math.SQRT1_2);
      return [...closed(ellipse(w / 2, h / 2, w / 2, h / 2)), ...strokes([[x, y], [w - x, h - y]], [[w - x, y], [x, h - y]])];
    }
    case 'flowChartDelay':
      return closed([...polygon([[0, 0], [w / 2, 0]], false), ...arc({ x: w / 2, y: 0 }, w / 2, h / 2, 270, 180), { op: 'L', p: { x: 0, y: h } }, { op: 'Z' }]);
    case 'flowChartDisplay':
      return closed([
        ...polygon([[0, h / 2], [w / 6, 0], [(w * 5) / 6, 0]], false),
        ...arc({ x: (w * 5) / 6, y: 0 }, w / 6, h / 2, 270, 180),
        { op: 'L', p: { x: w / 6, y: h } },
        { op: 'Z' },
      ]);
    case 'flowChartOnlineStorage':
      return closed([
        ...polygon([[w / 6, 0], [w, 0]], false),
        ...arc({ x: w, y: 0 }, w / 6, h / 2, 270, -180),
        { op: 'L', p: { x: w / 6, y: h } },
        ...arc({ x: w / 6, y: h }, w / 6, h / 2, 90, 180),
        { op: 'Z' },
      ]);
    case 'flowChartMagneticDrum': {
      const x = (w * 5) / 6;
      return [
        ...closed([
          ...polygon([[w / 6, 0], [x, 0]], false),
          ...arc({ x, y: 0 }, w / 6, h / 2, 270, 180),
          { op: 'L', p: { x: w / 6, y: h } },
          ...arc({ x: w / 6, y: h }, w / 6, h / 2, 90, 180),
          { op: 'Z' },
        ]),
        { segments: [{ op: 'M', p: { x, y: h } }, ...arc({ x, y: h }, w / 6, h / 2, 90, 180)], open: true },
      ];
    }
    case 'can':
    case 'flowChartMagneticDisk': {
      const r = geometry.preset === 'can' ? (m * a('adj', 25000)) / 2 : h / 6;
      return [
        ...closed([
          { op: 'M', p: { x: 0, y: r } },
          ...arc({ x: 0, y: r }, w / 2, r, 180, 180),
          { op: 'L', p: { x: w, y: h - r } },
          ...arc({ x: w, y: h - r }, w / 2, r, 0, 180),
          { op: 'Z' },
        ]),
        { segments: [{ op: 'M', p: { x: w, y: r } }, ...arc({ x: w, y: r }, w / 2, r, 0, 180)], open: true },
      ];
    }
    case 'diamond':
    case 'flowChartDecision':
      return closed(polygon([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]));
    case 'triangle': {
      const x = w * a('adj', 50000);
      return closed(polygon([[x, 0], [w, h], [0, h]]));
    }
    case 'rtTriangle':
      return closed(polygon([[0, 0], [w, h], [0, h]]));
    case 'parallelogram':
    case 'flowChartInputOutput': {
      const x = geometry.preset === 'flowChartInputOutput' ? w / 5 : m * a('adj', 25000);
      return closed(polygon([[x, 0], [w, 0], [w - x, h], [0, h]]));
    }
    case 'trapezoid': {
      const x = m * a('adj', 25000);
      return closed(polygon([[x, 0], [w - x, 0], [w, h], [0, h]]));
    }
    case 'hexagon': {
      const x = m * a('adj', 25000);
      return closed(polygon([[x, 0], [w - x, 0], [w, h / 2], [w - x, h], [x, h], [0, h / 2]]));
    }
    case 'octagon': {
      const x = m * a('adj', 29289);
      return closed(polygon([[x, 0], [w - x, 0], [w, x], [w, h - x], [w - x, h], [x, h], [0, h - x], [0, x]]));
    }
    case 'pentagon':
      return closed(polygon([[w / 2, 0], [w, h * 0.38], [w * 0.81, h], [w * 0.19, h], [0, h * 0.38]]));
    case 'homePlate': {
      const x = w - m * a('adj', 50000);
      return closed(polygon([[0, 0], [x, 0], [w, h / 2], [x, h], [0, h]]));
    }
    case 'chevron': {
      const x = m * a('adj', 50000);
      return closed(polygon([[0, 0], [w - x, 0], [w, h / 2], [w - x, h], [0, h], [x, h / 2]]));
    }
    case 'rightArrow': {
      const shaft = h * a('adj1', 50000);
      const head = m * a('adj2', 50000);
      const top = (h - shaft) / 2;
      return closed(polygon([[0, top], [w - head, top], [w - head, 0], [w, h / 2], [w - head, h], [w - head, h - top], [0, h - top]]));
    }
    case 'leftArrow': {
      const shaft = h * a('adj1', 50000);
      const head = m * a('adj2', 50000);
      const top = (h - shaft) / 2;
      return closed(polygon([[w, top], [head, top], [head, 0], [0, h / 2], [head, h], [head, h - top], [w, h - top]]));
    }
    case 'downArrow': {
      const shaft = w * a('adj1', 50000);
      const head = m * a('adj2', 50000);
      const left = (w - shaft) / 2;
      return closed(polygon([[left, 0], [w - left, 0], [w - left, h - head], [w, h - head], [w / 2, h], [0, h - head], [left, h - head]]));
    }
    case 'upArrow': {
      const shaft = w * a('adj1', 50000);
      const head = m * a('adj2', 50000);
      const left = (w - shaft) / 2;
      return closed(polygon([[left, h], [w - left, h], [w - left, head], [w, head], [w / 2, 0], [0, head], [left, head]]));
    }
    case 'plus': {
      const x = m * a('adj', 25000);
      return closed(polygon([[x, 0], [w - x, 0], [w - x, x], [w, x], [w, h - x], [w - x, h - x], [w - x, h], [x, h], [x, h - x], [0, h - x], [0, x], [x, x]]));
    }
    case 'snip1Rect': {
      const x = m * a('adj', 16667);
      return closed(polygon([[0, 0], [w - x, 0], [w, x], [w, h], [0, h]]));
    }
    case 'round2SameRect': {
      const r = m * a('adj1', 16667);
      const k = r * (1 - K);
      return closed([
        { op: 'M', p: { x: r, y: 0 } },
        { op: 'L', p: { x: w - r, y: 0 } },
        { op: 'C', c1: { x: w - k, y: 0 }, c2: { x: w, y: k }, p: { x: w, y: r } },
        { op: 'L', p: { x: w, y: h } },
        { op: 'L', p: { x: 0, y: h } },
        { op: 'L', p: { x: 0, y: r } },
        { op: 'C', c1: { x: 0, y: k }, c2: { x: k, y: 0 }, p: { x: r, y: 0 } },
        { op: 'Z' },
      ]);
    }
    default:
      return closed(polygon([[0, 0], [w, 0], [w, h], [0, h]]));
  }
}

/**
 * Where text goes inside a preset shape (its text rectangle), as insets from
 * the shape's box — the presets' own definitions, confirmed in Word. A rounded
 * rectangle keeps its text clear of the corners, a diamond to its middle.
 */
export function textRect(geometry: Geometry, w: number, h: number): { l: number; t: number; r: number; b: number } {
  const inset = (l: number, t = l, r = l, b = t) => ({ l, t, r, b });
  if ('custom' in geometry) return inset(0);
  const a = (name: string, fallback: number) => (geometry.adjust[name] ?? fallback) / 100000;
  const m = Math.min(w, h);
  /** The largest adjustment, as slanted shapes measure theirs. */
  const most = w / (m || 1);
  /** How much of a corner arc's radius lies outside its middle. */
  const corner = 1 - Math.SQRT1_2;
  /** A block arrow's text runs on into its head, as far as the shaft is wide. */
  const intoHead = (head: number, gap: number, across: number) => head - (gap * head) / (across / 2 || 1);
  switch (geometry.preset) {
    case 'roundRect':
      return inset(m * a('adj', 16667) * corner);
    case 'flowChartAlternateProcess':
      return inset((m / 6) * corner);
    case 'round2SameRect': {
      const x = m * a('adj1', 16667) * corner;
      return inset(x, x, x, 0);
    }
    case 'snip1Rect': {
      const x = (m * a('adj', 16667)) / 2;
      return inset(0, x, x, 0);
    }
    case 'ellipse':
    case 'flowChartConnector':
    case 'flowChartOr':
    case 'flowChartSummingJunction':
      return inset((w / 2) * corner, (h / 2) * corner);
    case 'diamond':
    case 'flowChartDecision':
    case 'flowChartSort':
    case 'flowChartCollate':
      return inset(w / 4, h / 4);
    case 'flowChartTerminator':
      return inset((w * 1018) / 21600, (h * 3163) / 21600);
    case 'triangle': {
      const x = (w * a('adj', 50000)) / 2;
      return inset(x, h / 2, w / 2 - x, 0);
    }
    case 'flowChartExtract':
      return inset(w / 4, h / 2, w / 4, 0);
    case 'flowChartMerge':
      return inset(w / 4, 0, w / 4, h / 2);
    case 'rtTriangle':
      return inset(w / 12, (h * 7) / 12, (w * 5) / 12, h / 12);
    case 'parallelogram': {
      const part = (1 + (5 * a('adj', 25000)) / most) / 12;
      return inset(part * w, part * h);
    }
    case 'trapezoid': {
      const part = a('adj', 25000) / (most / 2) / 3;
      return inset(part * w, part * h, part * w, 0);
    }
    case 'flowChartInputOutput':
    case 'flowChartManualOperation':
    case 'flowChartPreparation':
      return inset(w / 5, 0);
    case 'hexagon': {
      const slack = a('adj', 25000) - most / 4;
      const part = slack > 0 ? (4 + (6 * slack) / (most / 4)) / 24 : (2 + (4 * a('adj', 25000)) / (most / 2)) / 24;
      return inset(part * w, part * h);
    }
    case 'octagon':
      return inset((m * a('adj', 29289)) / 2);
    case 'pentagon':
      return inset(w * 0.19098, h * 0.23607, w * 0.19098, 0);
    case 'plus': {
      const x = m * a('adj', 25000);
      return w > h ? inset(0, x) : inset(x, 0);
    }
    case 'homePlate':
      return inset(0, 0, (m * a('adj', 50000)) / 2);
    case 'chevron':
      return inset(m * a('adj', 50000), 0);
    case 'rightArrow':
    case 'leftArrow': {
      const gap = (h - h * a('adj1', 50000)) / 2;
      const end = intoHead(m * a('adj2', 50000), gap, h);
      return geometry.preset === 'rightArrow' ? inset(0, gap, end) : inset(end, gap, 0);
    }
    case 'downArrow':
    case 'upArrow': {
      const gap = (w - w * a('adj1', 50000)) / 2;
      const end = intoHead(m * a('adj2', 50000), gap, w);
      return geometry.preset === 'downArrow' ? inset(gap, 0, gap, end) : inset(gap, end, gap, 0);
    }
    case 'flowChartDocument':
      return inset(0, 0, 0, (h * 4278) / 21600);
    case 'flowChartMultidocument':
      return inset(0, (h * 3675) / 21600, (w * 3005) / 21600, (h * 3578) / 21600);
    case 'flowChartPredefinedProcess':
      return inset(w / 8, 0);
    case 'flowChartInternalStorage':
      return inset(w / 8, h / 8, 0, 0);
    case 'flowChartManualInput':
    case 'flowChartPunchedCard':
      return inset(0, h / 5, 0, 0);
    case 'flowChartOffpageConnector':
      return inset(0, 0, 0, h / 5);
    case 'flowChartDelay':
      return inset(0, (h / 2) * corner, (w / 2) * corner);
    case 'flowChartDisplay':
    case 'flowChartOnlineStorage':
      return inset(w / 6, 0);
    case 'flowChartMagneticDrum':
      return inset(w / 6, 0, w / 3);
    case 'flowChartMagneticDisk':
      return inset(0, h / 3, 0, h / 6);
    case 'can': {
      const r = (m * a('adj', 25000)) / 2;
      return inset(0, 2 * r, 0, r);
    }
    default:
      return inset(0);
  }
}

/** Places a point of a shape's own box on the page: flip, rotate, move. */
export function place(box: Frame): (point: Point) => Point {
  const cx = box.w / 2;
  const cy = box.h / 2;
  const angle = (box.rot * Math.PI) / 180;
  const cos = Math.cos(angle);
  const sin = Math.sin(angle);
  return ({ x, y }) => {
    const fx = box.flipH ? box.w - x : x;
    const fy = box.flipV ? box.h - y : y;
    const dx = fx - cx;
    const dy = fy - cy;
    return { x: box.x + cx + dx * cos - dy * sin, y: box.y + cy + dx * sin + dy * cos };
  };
}

/** Closer to standing on its side than to lying flat: such a shape takes the room of its box turned. */
export const onItsSide = (rot: number) => Math.abs((((rot % 180) + 180) % 180) - 90) <= 45;

/** Points of one plane in another: x' = a·x + c·y + e, y' = b·x + d·y + f, y downwards. */
export type Turn = [a: number, b: number, c: number, d: number, e: number, f: number];

/** What `inner` places, placed again by `outer`. */
export const withinTurn = (outer: Turn, inner: Turn): Turn => [
  outer[0] * inner[0] + outer[2] * inner[1],
  outer[1] * inner[0] + outer[3] * inner[1],
  outer[0] * inner[2] + outer[2] * inner[3],
  outer[1] * inner[2] + outer[3] * inner[3],
  outer[0] * inner[4] + outer[2] * inner[5] + outer[4],
  outer[1] * inner[4] + outer[3] * inner[5] + outer[5],
];

/** Clockwise by `angle` degrees, with the plane's own origin landing on (x, y). */
export function turnTo(x: number, y: number, angle: number, flipH = false, flipV = false): Turn {
  const quarter = (((angle % 360) + 360) % 360) / 90;
  // Exact at the quarters, where most turned text stands.
  const [cos, sin] = Number.isInteger(quarter) ? [[1, 0], [0, 1], [-1, 0], [0, -1]][quarter] : [Math.cos((angle * Math.PI) / 180), Math.sin((angle * Math.PI) / 180)];
  const [h, v] = [flipH ? -1 : 1, flipV ? -1 : 1];
  return [cos * h, sin * h, -sin * v, cos * v, x, y];
}

export interface Edges {
  l: number;
  t: number;
  r: number;
  b: number;
}

export interface TextTurn {
  /** Text running down (90) or up (270) the shape. */
  vertical: 0 | 90 | 270;
  /** The text's own rotation within the shape, degrees. */
  turn: number;
  /** The text stays level however the shape is turned. */
  upright: boolean;
}

/** How a text body is turned, from the attributes of its bodyPr. */
export function textTurn({ vert = 'horz', rot, upright }: { vert?: string; rot?: string; upright?: string }): TextTurn {
  return {
    vertical: vert === 'vert270' ? 270 : vert === 'horz' ? 0 : 90,
    turn: (Number(rot) || 0) / 60000,
    upright: upright === '1' || upright === 'true',
  };
}

/** Where a shape's text goes: lines `width` long in `room` of height, set from (x, y) at an angle. */
export interface TextPlace {
  width: number;
  room: number;
  x: number;
  y: number;
  angle: number;
}

/** An upright text in a shape that lies on its side has the box turned on its side to itself. */
export const uprightOnSide = (box: Frame, { upright }: TextTurn) => upright && onItsSide(box.rot);

/**
 * Text turns with its shape, about the shape's middle; a shape flipped top to
 * bottom has it upside down, never mirrored. `keep` is what the text keeps
 * from each edge of its box, before any turn. A rotation of the text itself
 * goes about the middle of the shape (`own` false) or of the text's area.
 */
export function placeText(box: Frame, turning: TextTurn, keep: Edges, own: boolean): TextPlace {
  const { vertical, turn, upright } = turning;
  const middle = { x: box.x + box.w / 2, y: box.y + box.h / 2 };
  const [w, h] = uprightOnSide(box, turning) ? [box.h, box.w] : [box.w, box.h];
  const inner = { x: middle.x - w / 2 + keep.l, y: middle.y - h / 2 + keep.t, w: Math.max(1, w - keep.l - keep.r), h: Math.max(0, h - keep.t - keep.b) };

  let point = vertical === 90 ? { x: inner.x + inner.w, y: inner.y } : vertical === 270 ? { x: inner.x, y: inner.y + inner.h } : { x: inner.x, y: inner.y };
  const about = (centre: Point, angle: number) => {
    const [a, b, c, d] = turnTo(0, 0, angle);
    const [dx, dy] = [point.x - centre.x, point.y - centre.y];
    point = { x: centre.x + a * dx + c * dy, y: centre.y + b * dx + d * dy };
  };
  if (turn) about(own ? { x: inner.x + inner.w / 2, y: inner.y + inner.h / 2 } : middle, turn);
  const whole = upright ? 0 : box.rot + (box.flipV ? 180 : 0);
  if (whole) about(middle, whole);
  return {
    width: vertical ? Math.max(1, inner.h) : inner.w,
    room: vertical ? inner.w : inner.h,
    ...point,
    angle: (((vertical + turn + whole) % 360) + 360) % 360,
  };
}

/** A group member's box on the page, from its place among the others and the group's own flips and turn. */
export function withinGroup(member: Frame, group: Frame): Frame {
  const [a, b, c, d] = turnTo(0, 0, group.rot, group.flipH, group.flipV);
  const middle = { x: group.x + group.w / 2, y: group.y + group.h / 2 };
  const x = member.x + member.w / 2 - middle.x;
  const y = member.y + member.h / 2 - middle.y;
  return {
    x: middle.x + a * x + c * y - member.w / 2,
    y: middle.y + b * x + d * y - member.h / 2,
    w: member.w,
    h: member.h,
    rot: (group.flipH !== group.flipV ? -member.rot : member.rot) + group.rot,
    flipH: member.flipH !== group.flipH,
    flipV: member.flipV !== group.flipV,
  };
}

/** A box in a group's own measures, stretched to the group's size. One on its side is stretched the way it lies. */
export function stretched(box: { x: number; y: number; w: number; h: number }, rot: number, to: { x: number; y: number; sx: number; sy: number }) {
  const [w, h] = onItsSide(rot) ? [box.w * to.sy, box.h * to.sx] : [box.w * to.sx, box.h * to.sy];
  return { x: to.x + (box.x + box.w / 2) * to.sx - w / 2, y: to.y + (box.y + box.h / 2) * to.sy - h / 2, w, h };
}

const f = (value: number) => value.toFixed(3);

export function toSvg(segments: Segment[], map: (point: Point) => Point): string {
  return segments
    .map((segment) => {
      if (segment.op === 'Z') return 'Z';
      const p = map(segment.p);
      if (segment.op === 'C') {
        const c1 = map(segment.c1);
        const c2 = map(segment.c2);
        return `C${f(c1.x)},${f(c1.y)} ${f(c2.x)},${f(c2.y)} ${f(p.x)},${f(p.y)}`;
      }
      return `${segment.op}${f(p.x)},${f(p.y)}`;
    })
    .join(' ');
}

/* ==========================================================================
   Lines
   ========================================================================== */

/** Preset dashes, dash and gap in turn, in line widths. Measured in Word. */
export const DASHES: Record<string, number[]> = {
  dash: [4, 3],
  sysDash: [3, 1],
  dot: [1, 3],
  sysDot: [1, 1],
  lgDash: [8, 3],
  dashDot: [4, 3, 1, 3],
  lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

/** What a line ends in: an arrowhead, a dot, a diamond. */
export interface LineEnd {
  type: string;
  w: string;
  len: string;
}

export function readLineEnd(node: Element | undefined): LineEnd | undefined {
  const type = attr(node, 'type');
  if (!type || type === 'none') return undefined;
  return { type, w: attr(node, 'w') ?? 'med', len: attr(node, 'len') ?? 'med' };
}

/** An open outline as straight steps, curves cut fine. */
function flatten(segments: Segment[]): Point[] {
  const out: Point[] = [];
  for (const segment of segments) {
    if (segment.op === 'Z') continue;
    if (segment.op === 'C') {
      const from = out[out.length - 1] ?? segment.c1;
      for (let step = 1; step <= 24; step++) {
        const t = step / 24;
        const u = 1 - t;
        const mix = (axis: 'x' | 'y') => u ** 3 * from[axis] + 3 * u * u * t * segment.c1[axis] + 3 * u * t * t * segment.c2[axis] + t ** 3 * segment.p[axis];
        out.push({ x: mix('x'), y: mix('y') });
      }
    } else out.push(segment.p);
  }
  return out;
}

/** Where a line first comes within `reach` of its end, and the step it is on. */
function approach(points: Point[], reach: number): { index: number; point: Point } | undefined {
  const tip = points[points.length - 1];
  for (let index = points.length - 2; index >= 0; index--) {
    const from = points[index];
    if (Math.hypot(from.x - tip.x, from.y - tip.y) < reach) continue;
    // Between `from`, too far, and the next point, near enough.
    const to = points[index + 1];
    let [far, near] = [0, 1];
    for (let turn = 0; turn < 30; turn++) {
      const t = (far + near) / 2;
      if (Math.hypot(from.x + (to.x - from.x) * t - tip.x, from.y + (to.y - from.y) * t - tip.y) < reach) near = t;
      else far = t;
    }
    return { index, point: { x: from.x + (to.x - from.x) * far, y: from.y + (to.y - from.y) * far } };
  }
  return undefined;
}

/**
 * A line with its ends drawn: the line itself, stopped short of a pointed
 * head so it does not stick out past the tip; heads to fill; open heads to
 * stroke with the line's width and round caps.
 *
 * Measured in Word at line widths from 0.5 to 6pt: a head is 2, 3, or 5 line
 * widths long and across, counting the line as 2pt at least; it points along
 * the chord from where the line comes within its length of the tip; dots and
 * diamonds sit centred on the end.
 */
export function lineEnds(segments: Segment[], width: number, head?: LineEnd, tail?: LineEnd): { line: Segment[]; fills: Segment[][]; strokes: Segment[][] } {
  const fills: Segment[][] = [];
  const strokes: Segment[][] = [];
  const unit = Math.max(width, 2);
  const times = (value: string) => (value === 'sm' ? 2 : value === 'lg' ? 5 : 3);

  const finish = (points: Point[], end: LineEnd): Point[] => {
    const tip = points[points.length - 1];
    const length = times(end.len) * unit;
    const half = (times(end.w) * unit) / 2;
    const back = approach(points, length)?.point ?? points[0];
    const reach = Math.hypot(tip.x - back.x, tip.y - back.y);
    if (reach < 0.001) return points;
    const ux = (tip.x - back.x) / reach;
    const uy = (tip.y - back.y) / reach;
    /** A point so far behind the tip, and so far to its side. */
    const at = (behind: number, side: number): [number, number] => [tip.x - ux * behind - uy * side, tip.y - uy * behind + ux * side];
    let pull = 0;
    if (end.type === 'oval') {
      const turn = (point: Point): Point => {
        const [x, y] = at(-point.x, point.y);
        return { x, y };
      };
      fills.push(ellipse(0, 0, length / 2, half).map((segment): Segment => {
        if (segment.op === 'Z') return segment;
        if (segment.op === 'C') return { op: 'C', c1: turn(segment.c1), c2: turn(segment.c2), p: turn(segment.p) };
        return { op: segment.op, p: turn(segment.p) };
      }));
    } else if (end.type === 'diamond') {
      fills.push(polygon([at(-length / 2, 0), at(0, half), at(length / 2, 0), at(0, -half)]));
    } else if (end.type === 'arrow') {
      const wide = ((times(end.w) + 0.5) * unit) / 2;
      // Moved back so that the mitred corner of the stroke is what touches.
      pull = (width / 2) * (Math.hypot(wide, length) / wide);
      strokes.push(polygon([at(pull + length, wide), at(pull, 0), at(pull + length, -wide)], false));
    } else if (end.type === 'stealth') {
      pull = (length * 2) / 3;
      fills.push(polygon([at(0, 0), at(length, half), at(pull, 0), at(length, -half)]));
    } else {
      pull = length - unit / 2;
      fills.push(polygon([at(0, 0), at(length, half), at(length, -half)]));
    }
    if (pull === 0) return points;
    const stop = approach(points, pull);
    return stop ? [...points.slice(0, stop.index + 1), stop.point] : points.slice(0, 1);
  };

  let points = flatten(segments);
  if (points.length < 2 || (!head && !tail)) return { line: segments, fills, strokes };
  const whole = points;
  if (tail) points = finish(points, tail);
  // The head is aimed along the whole line, not what the tail left of it.
  if (head) {
    const start = finish([...whole].reverse(), head).reverse();
    const kept = whole.length - start.length;
    points = [start[0], ...points.slice(kept + 1)];
  }
  return { line: points.length > 1 ? polygon(points.map(({ x, y }) => [x, y]), false) : [], fills, strokes };
}
