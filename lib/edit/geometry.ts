/** A page as pdf.js showed it, so that both agree on where its top left corner is. */
export interface PageGeometry {
  /** The visible part, in the page's own coordinates: left, bottom, right, top. */
  view: number[];
  rotate: number;
  userUnit: number;
  /** As shown: rotated, in points. */
  width: number;
  height: number;
}

/** From the page as shown, y upwards from its bottom left corner, to the page's own coordinates. */
export function upright({ view: [x0, y0, x1, y1], rotate, userUnit }: PageGeometry): [number, number, number, number, number, number] {
  const s = 1 / userUnit;
  switch (((rotate % 360) + 360) % 360) {
    case 90:
      return [0, s, -s, 0, x1, y0];
    case 180:
      return [-s, 0, 0, -s, x1, y1];
    case 270:
      return [0, -s, s, 0, x0, y1];
    default:
      return [s, 0, 0, s, x0, y0];
  }
}
