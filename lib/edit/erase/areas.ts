import type { Box } from '../marks';
import { type PageGeometry, upright } from '../geometry';
import type { Area } from './pictures';
import { bounds, corners } from './shapes';

export interface ErasedPage {
  index: number;
  geometry: PageGeometry;
  /** On the page as shown, y downwards. */
  areas: (Box & { color: string })[];
}

/** An area in the page's own coordinates. */
export function areaOf(box: Box & { color: string }, geometry: PageGeometry): Area {
  const { height } = geometry;
  return { ...bounds(corners(box.x, height - box.y - box.h, box.x + box.w, height - box.y, upright(geometry))), color: box.color };
}
