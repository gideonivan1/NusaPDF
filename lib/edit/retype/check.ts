/** A second opinion on lines that were changed: pdf.js reads the result. */

import type { Letter } from '../letters';
import type { Expected, RetypedPage } from './pieces';

/** How far the two readings of one place may lie apart, in points. */
const SLACK = 0.75;

const near = (letter: Letter, x: number, y: number) => Math.abs(letter.placed[4] - x) < SLACK && Math.abs(letter.placed[5] - y) < SLACK;

/** Whether the new words are there, and every other letter still is where it was. */
export function isRetyped(before: Letter[], after: Letter[], take: RetypedPage['take'], expected: Expected[]): boolean {
  const taken = new Set(take.map(({ x, y, code }) => `${x}/${y}/${code}`));
  const rest = before.filter(({ placed, code }) => !taken.has(`${placed[4]}/${placed[5]}/${code}`));
  if (rest.some((letter, index) => !after[index] || after[index].text !== letter.text || !near(after[index], letter.placed[4], letter.placed[5]))) return false;
  // What is new comes last.
  const added = after.slice(rest.length).filter(({ text }) => text.trim());
  return added.length === expected.length && expected.every(({ text, x, y }, index) => added[index].text.normalize('NFKC') === text.normalize('NFKC') && near(added[index], x, y));
}
