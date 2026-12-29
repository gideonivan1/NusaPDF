/** The fonts of a document: how the browser knows them, and which letters they are seen to have. */

import type { Letter, PdfjsFont } from '../letters';
import type { DocumentFont } from './lines';

export type DocumentFonts = Record<string, DocumentFont>;

/** Notes the letters a page is set with, and the fonts they come from. */
export function learn(fonts: DocumentFonts, letters: Letter[], infoOf: (id: string) => PdfjsFont | undefined): void {
  for (const { fontId, text, code, char, width, plain } of letters) {
    if (!plain) continue;
    const info = fonts[fontId] ? undefined : infoOf(fontId);
    if (info) fonts[fontId] = known(info);
    const font = fonts[fontId];
    // Only what stands for one letter can be typed.
    if (!font || !char || code < 0 || [...text].length !== 1 || font.letters.has(text)) continue;
    font.letters.set(text, { code, char, width });
  }
}

function known(info: PdfjsFont): DocumentFont {
  return {
    family: info.systemFontInfo?.css ?? `"${info.loadedName}", ${info.fallbackName ?? 'sans-serif'}`,
    weight: info.black ? '900' : info.bold ? 'bold' : 'normal',
    slant: info.italic ? 'italic' : 'normal',
    file: alike(info),
    letters: new Map(),
  };
}

const FAMILIES: [RegExp, string][] = [
  [/arial ?narrow|narrow|condensed/i, 'LiberationSansNarrow'],
  [/calibri|carlito/i, 'Carlito'],
  [/cambria|caladea/i, 'Caladea'],
  [/courier|mono|consolas|typewriter|cmtt/i, 'LiberationMono'],
  [/arial|helvetica|verdana|tahoma|sans|segoe|roboto|gothic/i, 'LiberationSans'],
  [/times|serif|roman|georgia|garamond|bookman|cmr|cmbx|cmti|palatino/i, 'LiberationSerif'],
];

/** The one of our fonts that looks most like it. */
export function alike({ name = '', fallbackName = '', bold, black, italic }: PdfjsFont): string {
  const plain = name.replace(/^[A-Z]{6}\+/, '').replace(/[_-]/g, ' ');
  const family = FAMILIES.find(([pattern]) => pattern.test(plain))?.[1] ?? (fallbackName === 'serif' ? 'LiberationSerif' : fallbackName === 'monospace' ? 'LiberationMono' : 'LiberationSans');
  const heavy = bold || black || /bold|black|heavy|cmbx/i.test(plain);
  const slanted = italic || /italic|oblique|cmti/i.test(plain);
  return `${family}-${heavy ? (slanted ? 'BoldItalic' : 'Bold') : slanted ? 'Italic' : 'Regular'}.ttf`;
}
