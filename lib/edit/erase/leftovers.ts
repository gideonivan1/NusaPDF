/**
 * A second opinion. pdf.js finds the letters of a page by its own reading of
 * the file and its fonts, and says whether any is still in an erased area, and
 * whether every other one is still where it was.
 */

import type { Letter } from '../letters';
import type { Area } from './pictures';
import { grown, quadMeets } from './shapes';

/** How far the two readings of one place may lie apart, in points. */
const SLACK = 0.75;

/** What stood in the areas, a line at a time. */
export function wordsIn(letters: Letter[], areas: Area[]): string[] {
  const out: string[] = [];
  let current = '';
  for (const { text, core } of letters) {
    if (areas.some((area) => quadMeets(core, area))) current += text;
    else if (current) {
      out.push(current);
      current = '';
    }
  }
  return [...out, current].map((words) => words.trim()).filter(Boolean);
}

/** Whether just what was in the areas is gone. */
export function isClean(before: Letter[], after: Letter[], areas: Area[]): boolean {
  if (after.some(({ core }) => areas.some((area) => quadMeets(core, grown(area, -SLACK))))) return false;
  // Letters are drawn in the same order, so the two lists run side by side.
  let at = 0;
  for (const { text, core } of before) {
    const next = after[at];
    if (next && next.text === text && Math.abs(next.core[0][0] - core[0][0]) < SLACK && Math.abs(next.core[0][1] - core[0][1]) < SLACK) {
      at++;
      continue;
    }
    if (!areas.some((area) => quadMeets(core, grown(area, SLACK)))) return false;
  }
  return at === after.length;
}
