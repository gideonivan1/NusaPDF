/**
 * Combines Tesseract's Indonesian and English readings of the same image.
 *
 * Neither model is enough alone:
 *
 * - `ind` reads Indonesian scans better, but `%` was never among the characters
 *   it was trained on (nor `+ = ; < >` and `Q q`). It does not leave a gap; it
 *   substitutes digits, so "87,5%" comes out as "87,526" and "100%" as "10096" —
 *   wrong numbers that look right. No dictionary or setting can add a character
 *   to a trained network.
 * - `eng` knows those characters but misreads more of everything else.
 *
 * So `ind` leads, and a word is taken from `eng` only where it holds a character
 * `ind` cannot produce. Everywhere else the second reading serves as a check:
 * where the two disagree, the word is marked uncertain.
 */

export interface OcrWord {
  text: string;
  /** 0-100, as Tesseract reports it. */
  confidence: number;
  /** Pixels: x0, y0, x1, y1. */
  box: [number, number, number, number];
  /** Where the text line sits and how tall it is, in pixels. */
  baseline: number;
  size: number;
}

export interface MergedWord extends OcrWord {
  /** The two models did not agree, so a person should check this word. */
  uncertain: boolean;
}

const PERCENT = /^[^\p{L}\d]*[<>+\-±]*\d[\d.,]*%[^\p{L}\d]*$/u;
const SYMBOL = /^(?=.*[+=;<>])[+=;<>/-]+$/;
const WORD_WITH_Q = /^[^\p{L}]*[\p{L}-]*[Qq][\p{L}-]*[^\p{L}]*$/u;

/** Does this `eng` word hold something `ind` is unable to read, credibly enough? */
function fillsGap({ text, confidence }: OcrWord): boolean {
  if (PERCENT.test(text)) return confidence >= 50;
  if (SYMBOL.test(text)) return confidence >= 70;
  if (WORD_WITH_Q.test(text)) return confidence >= 75;
  return text.endsWith(';') && confidence >= 85;
}

/** Shared area as a fraction of the smaller box. */
function overlap(a: OcrWord['box'], b: OcrWord['box']): number {
  const width = Math.min(a[2], b[2]) - Math.max(a[0], b[0]);
  const height = Math.min(a[3], b[3]) - Math.max(a[1], b[1]);
  if (width <= 0 || height <= 0) return 0;
  const area = (box: OcrWord['box']) => (box[2] - box[0]) * (box[3] - box[1]);
  return (width * height) / Math.min(area(a), area(b));
}

/** "87,5%" is only trustworthy if `ind` saw the same digits before the sign. */
function sameDigits(eng: string, ind: string): boolean {
  const digits = eng.match(/\d[\d.,]*(?=%)/)?.[0];
  return digits === undefined || ind.includes(digits);
}

/** Lines of words in, lines of words out, in the order `ind` found them. */
export function mergeReadings(ind: OcrWord[][], eng: OcrWord[][]): MergedWord[][] {
  const candidates = eng.flat();
  const used = new Set<OcrWord>();

  return ind.map((line) =>
    line.flatMap((word): MergedWord[] => {
      const matches = candidates.filter((other) => overlap(word.box, other.box) > 0.5);

      if (matches.some(fillsGap)) {
        // One `ind` word can span several `eng` words and the reverse; each
        // `eng` word is emitted once.
        const fresh = matches.filter((other) => !used.has(other));
        for (const other of fresh) used.add(other);
        return fresh.map((other) => ({ ...other, uncertain: !sameDigits(other.text, word.text) }));
      }

      const second = matches.map((other) => other.text).join(' ');
      return [{ ...word, uncertain: second !== word.text }];
    }),
  );
}
