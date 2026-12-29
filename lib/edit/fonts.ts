'use client';

/**
 * The fonts of added text, as the browser shows them. They are the very files
 * that go into the PDF, measured letter by letter as the PDF sets them.
 */

import { NusaError } from '@/lib/errors';
import type { Metrics } from './ink';

interface LoadedFont {
  data: Uint8Array;
  metrics: Metrics;
}

const loading = new Map<string, Promise<LoadedFont>>();
const loaded = new Map<string, LoadedFont>();

/** The name the browser knows a font file by. */
export const familyOf = (file: string) => `NusaEdit-${file.replace(/\.ttf$/, '')}`;

/** Close enough to lay text out with until the font is there. */
const STAND_IN: Metrics = { ascent: 0.905, descent: 0.212, width: (text) => [...text].length * 0.5 };

export const metricsOf = (file: string): Metrics => loaded.get(file)?.metrics ?? STAND_IN;

export function loadFont(file: string): Promise<LoadedFont> {
  let font = loading.get(file);
  if (!font) {
    font = fetchFont(file);
    loading.set(file, font);
    // A download that failed may be tried again.
    font.then((ready) => loaded.set(file, ready)).catch(() => loading.delete(file));
  }
  return font;
}

async function fetchFont(file: string): Promise<LoadedFont> {
  const response = await fetch(`/fonts/${file}`);
  if (!response.ok) throw new NusaError('E_NETWORK', `Huruf ${file} gagal dimuat`);
  const data = new Uint8Array(await response.arrayBuffer());
  document.fonts.add(await new FontFace(familyOf(file), data as BufferSource).load());

  const context = document.createElement('canvas').getContext('2d');
  if (!context) throw new NusaError('E_UNKNOWN', 'Canvas 2D tidak tersedia');
  context.font = `1000px "${familyOf(file)}"`;
  const { fontBoundingBoxAscent, fontBoundingBoxDescent } = context.measureText('x');
  const widths = new Map<string, number>();
  const widthOf = (letter: string) => {
    let width = widths.get(letter);
    if (width === undefined) widths.set(letter, (width = context.measureText(letter).width / 1000));
    return width;
  };
  return {
    data,
    metrics: {
      ascent: fontBoundingBoxAscent / 1000,
      descent: fontBoundingBoxDescent / 1000,
      width: (text) => [...text].reduce((sum, letter) => sum + widthOf(letter), 0),
    },
  };
}

/** The letters of a text its font has no shape for, which the PDF will lack. */
export async function lettersMissing(text: string, file: string): Promise<string[]> {
  // Every font has the letters of Western languages.
  const unusual = [...new Set(text.normalize('NFC'))].filter((letter) => letter.codePointAt(0)! > 0xff && letter.trim() !== '');
  if (unusual.length === 0) return [];
  const [{ data }, { default: fontkit }] = await Promise.all([loadFont(file), import('@pdf-lib/fontkit')]);
  const font = (fontkit as unknown as { create: (data: Uint8Array) => { hasGlyphForCodePoint: (code: number) => boolean } }).create(data);
  // Joiners and variation selectors have no shape of their own.
  return unusual.filter((letter) => !/[\u200b-\u200d\ufe00-\ufe0f]/.test(letter) && !font.hasGlyphForCodePoint(letter.codePointAt(0)!));
}
