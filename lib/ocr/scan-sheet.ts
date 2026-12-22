/** Hands a measured scan to the worksheet layout as printed lines and ruled cells. */
import { layOutSheet, type PrintedLine, type Segment, type SheetLayout } from '../office/sheet-layout';
import type { ScanPage, ScanWord } from './scan-page';

/** A gap this many times the height of the letters separates columns. */
const WIDE_GAP = 1.5;

export function buildScanSheet(page: ScanPage, { markUncertain }: { markUncertain: boolean }): SheetLayout {
  const { lines, digital, tables, pictures } = page;
  const print = (words: ScanWord[]) => printed(words, markUncertain);

  const outside = lines.filter(({ inTable }) => !inTable).flatMap((line) => line.words);
  for (const { text, x0, x1, top, bottom, baseline } of digital) {
    if (text.trim()) outside.push({ text: text.trim(), uncertain: false, x0, x1, y0: top, y1: bottom, baseline, stem: 0 });
  }

  return layOutSheet(
    linesOf(outside).map(print),
    tables.map(({ y0, rowCount, columns, cells }) => ({
      top: y0,
      rowCount,
      columns,
      cells: cells.map(({ rect, lines: inside, ...place }) => ({
        ...place,
        lines: inside.map(print),
        unread:
          markUncertain &&
          inside.length === 0 &&
          pictures.some(({ x0, y0: top, x1, y1 }) => {
            const [x, y] = [(x0 + x1) / 2, (top + y1) / 2];
            return x > rect.x0 && x < rect.x1 && y > rect.y0 && y < rect.y1;
          }),
      })),
    })),
  );
}

/** OCR hands over each column by itself, so lines have to be found again. */
function linesOf(words: ScanWord[]): ScanWord[][] {
  const lines: ScanWord[][] = [];
  for (const word of [...words].sort((a, b) => a.baseline - b.baseline)) {
    const line = lines.at(-1);
    if (line && word.baseline - line[0].baseline < Math.max(3, (word.y1 - word.y0) * 0.5)) line.push(word);
    else lines.push([word]);
  }
  return lines;
}

/** Cuts a line at its wide gaps. */
function printed(line: ScanWord[], markUncertain: boolean): PrintedLine {
  const words = [...line].sort((a, b) => a.x0 - b.x0);
  const heights = words.map(({ y0, y1 }) => y1 - y0).sort((a, b) => a - b);
  const gap = heights[heights.length >> 1] * WIDE_GAP;
  const segments: Segment[] = [];
  for (const { text, x0, x1, uncertain } of words) {
    const marked = (markUncertain && uncertain) || undefined;
    const last = segments.at(-1);
    if (last && x0 - last.x1 < gap) {
      last.text += ` ${text}`;
      last.x1 = Math.max(last.x1, x1);
      last.marked ||= marked;
    } else segments.push({ x0, x1, text, marked });
  }
  return { top: Math.min(...words.map(({ y0 }) => y0)), baseline: words[0].baseline, segments };
}
