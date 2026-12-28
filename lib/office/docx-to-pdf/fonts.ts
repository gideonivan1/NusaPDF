/**
 * Fonts for Word and PowerPoint to PDF.
 *
 * Line breaks and page breaks depend on glyph widths to a fraction of a
 * point, so the output can only match Word if the text is measured — and
 * drawn — with fonts whose metrics equal the ones Word used. Browsers cannot
 * hand us Arial's bytes, so NusaPDF ships metric-compatible open fonts:
 *
 *   Arial            → Liberation Sans         (identical advance widths)
 *   Arial Narrow     → Liberation Sans Narrow  (identical)
 *   Times New Roman  → Liberation Serif        (identical)
 *   Courier New      → Liberation Mono         (identical)
 *   Calibri          → Carlito                 (identical)
 *   Cambria          → Caladea                 (identical; 2013 release, see below)
 *
 * Verified glyph by glyph against the Windows originals. Files load on first
 * use only, and pdf-lib subsets them into the PDF.
 *
 * Some fonts have no open twin. For those NusaPDF carries only the original's
 * advance widths (metrics.ts): text is measured with them and drawn with a
 * look-alike stretched to match, so it breaks and aligns like the original.
 *
 *   Gill Sans MT     → Carlito, at Gill Sans widths
 *   Aptos            → Carlito, at Aptos widths (its small letters are as tall)
 *
 * Caladea must be the release of 2013 (version 1.002, from ChromeOS). The one
 * on Google Fonts since 2020 was redrawn: hardly a letter of it is still as
 * wide as Cambria's. It has no Greek or Cyrillic, and its arrows are stunted;
 * Liberation Serif draws those, at Cambria's widths.
 *
 * Signs no bundled font has (⇒, ✓, ☐, ℃, …) are drawn as signs.ts says.
 */

import { PDFDict, PDFName, StandardFonts, type PDFDocument, type PDFFont } from 'pdf-lib';
import { drawSign, signHabits, signOf, type Sign, type SignPart } from './signs';
import { symbolCode, symbolFont, type SymbolFont } from './symbol-fonts';
import { APTOS, APTOS_DISPLAY, APTOS_NARROW, CAMBRIA, GILL_SANS, ruleMetrics, type RuleMetrics, type ScriptMetrics, type WidthTable } from './metrics';

export type FontLoader = (file: string) => Promise<Uint8Array>;

interface Family {
  regular: string;
  bold: string;
  italic: string;
  boldItalic: string;
}

const face = (base: string): Family => ({
  regular: `${base}-Regular.ttf`,
  bold: `${base}-Bold.ttf`,
  italic: `${base}-Italic.ttf`,
  boldItalic: `${base}-BoldItalic.ttf`,
});

const SANS = face('LiberationSans');
const NARROW = face('LiberationSansNarrow');
const SERIF = face('LiberationSerif');
const MONO = face('LiberationMono');
const CARLITO = face('Carlito');
const CALADEA = face('Caladea');

const FAMILIES: Record<string, Family> = {
  arial: SANS,
  helvetica: SANS,
  'arial unicode ms': SANS,
  'liberation sans': SANS,
  'arial narrow': NARROW,
  'liberation sans narrow': NARROW,
  'times new roman': SERIF,
  times: SERIF,
  'liberation serif': SERIF,
  cambria: CALADEA,
  'cambria math': CALADEA,
  caladea: CALADEA,
  'courier new': MONO,
  courier: MONO,
  consolas: MONO,
  'liberation mono': MONO,
  calibri: CARLITO,
  'calibri light': CARLITO,
  carlito: CARLITO,
  'gill sans mt': CARLITO,
  'gill sans': CARLITO,
  aptos: CARLITO,
  'aptos display': CARLITO,
  'aptos narrow': CARLITO,
};

/** Width tables of fonts drawn by a look-alike, or by a twin that lacks some characters, by family. */
const PROXIED: Record<string, Record<'regular' | 'bold' | 'italic' | 'boldItalic', WidthTable>> = {
  'gill sans mt': GILL_SANS,
  'gill sans': GILL_SANS,
  aptos: APTOS,
  'aptos display': APTOS_DISPLAY,
  'aptos narrow': APTOS_NARROW,
  cambria: CAMBRIA,
  caladea: CAMBRIA,
  // Ordinary text; equations measure their own characters. It comes in one
  // style only, so bold and italic are as wide.
  'cambria math': { regular: CAMBRIA.regular, bold: CAMBRIA.regular, italic: CAMBRIA.regular, boldItalic: CAMBRIA.regular },
};

export function widthTable(name: string | undefined, bold: boolean, italic: boolean): WidthTable | undefined {
  const family = PROXIED[(name ?? '').trim().toLowerCase()];
  if (!family) return undefined;
  return family[bold && italic ? 'boldItalic' : bold ? 'bold' : italic ? 'italic' : 'regular'];
}

/** Symbol-font code points Word uses for bullets, in text that names another font, and what they look like. */
const SYMBOL_MAP: Record<number, string> = {
  0xf0b7: '•',
  0xf0a7: '▪',
  0xf076: '❖',
  0xf0d8: '➢',
  0xf0fc: '✓',
  0xf0a8: '□',
  0xf06e: '■',
  0xf0e0: '→',
  0xf0de: '⇒',
  0xf02d: '-',
};

export function familyFor(name: string | undefined): Family {
  const key = (name ?? '').trim().toLowerCase();
  if (FAMILIES[key]) return FAMILIES[key];
  if (/cambria/.test(key)) return CALADEA;
  if (/serif|roman|times|georgia|garamond|book|century|palatino|constantia/.test(key) && !/sans/.test(key)) return SERIF;
  if (/mono|courier|consol/.test(key)) return MONO;
  if (/narrow|condensed/.test(key)) return NARROW;
  if (/calibri|candara|corbel|aptos/.test(key)) return CARLITO;
  return SANS;
}

/**
 * Word sizes a line from the symbol font's own metrics — Symbol's are taller
 * than Arial's — so a bulleted line can be taller than a plain one.
 */
export function symbolMetrics(name: string | undefined): { ascent: number; descent: number } | undefined {
  return symbolFont(name);
}

export function fileFor(name: string | undefined, bold: boolean, italic: boolean): string {
  const family = familyFor(name);
  return bold && italic ? family.boldItalic : bold ? family.bold : italic ? family.italic : family.regular;
}

/** The file that draws what a font's own file has no glyph for. */
const spareFor = (file: string) => (file.startsWith('Caladea') ? file.replace('Caladea', 'LiberationSerif') : undefined);

/**
 * Makes text in a symbol font its signs' numbers (see symbol-fonts.ts), and
 * maps private-use code points in other fonts to real characters.
 */
export function mapSymbols(text: string, fontName: string | undefined): string {
  const symbolic = /symbol|wingdings|webdings/i.test(fontName ?? '');
  const known = symbolFont(fontName) !== undefined;
  let out = '';
  for (const character of text) {
    const code = character.codePointAt(0) ?? 0;
    // "Drawn as text" and "drawn as an emoji" show nothing themselves.
    if (code === 0xfe0e || code === 0xfe0f) continue;
    if (known) out += code === 0xf020 ? ' ' : String.fromCodePoint(symbolCode(code, fontName) ?? code);
    else if (code >= 0xf000 && code <= 0xf0ff) out += SYMBOL_MAP[code] ?? (symbolic ? '•' : String.fromCharCode(code - 0xf000));
    else out += character;
  }
  return out;
}

interface FontkitGlyph {
  advanceWidth: number;
  id: number;
  bbox?: { minX: number; minY: number; maxX: number; maxY: number };
}

interface FontkitFont {
  unitsPerEm: number;
  ascent: number;
  descent: number;
  lineGap: number;
  underlinePosition: number;
  underlineThickness: number;
  'OS/2'?: { winAscent?: number; winDescent?: number; ySuperscriptYSize?: number; ySuperscriptYOffset?: number; ySubscriptYOffset?: number };
  hasGlyphForCodePoint(code: number): boolean;
  glyphForCodePoint(code: number): FontkitGlyph;
  layout(text: string, features?: string[]): { positions: { xAdvance: number }[]; glyphs: FontkitGlyph[] };
}

interface Fontkit {
  create(data: Uint8Array): FontkitFont;
}

/** Signs Caladea has, but so small or narrow that Liberation Serif's look more like Cambria's. */
const SPARE_SIGNS = new Set('ⁿ•℅←↑→↓↔↕∏∑∞∟∩≡');

/** Word sizes and moves scripts and small capitals in half points. */
export const halfPoint = (value: number) => Math.round(value * 2) / 2;

export class Face {
  readonly ascent: number;
  readonly descent: number;
  /** External leading Word adds to single spacing. */
  readonly leading: number;
  private readonly scripts: ScriptMetrics;
  readonly underlinePosition: number;
  readonly underlineThickness: number;
  /** Where Word draws underlines and strikes: the original font's values. */
  readonly rules: RuleMetrics;
  private readonly widths = new Map<number, number>();
  /** The original font's advance widths, per em, when a look-alike draws it. */
  private readonly table?: Map<number, number>;
  /** Drawn by a look-alike and stretched to the original's widths. */
  readonly proxied: boolean;
  /** Kerning adjustments per em, by character pair. */
  private readonly kerns = new Map<string, number>();
  private readonly tableKerning: boolean;

  readonly file: string;
  readonly pdf: PDFFont;
  private readonly font: FontkitFont;
  /** Draws the characters this font does not have. */
  private readonly spare?: Face;
  private readonly spared = new Map<number, boolean>();
  /** The PDF's own symbol fonts, taken in when a sign first needs them. */
  private readonly signSets?: () => Face[];
  private readonly ownSigns: Map<number, number>;
  private readonly borrowedSigns: Set<number>;
  private readonly signs = new Map<number, SignPart[] | null>();
  /** The Windows symbol font this stands for. */
  private readonly symbolic?: SymbolFont;

  constructor(file: string, pdf: PDFFont, font: FontkitFont, metrics?: { ascent: number; descent: number }, table?: WidthTable, rules?: RuleMetrics, spare?: Face, name = '', signSets?: () => Face[]) {
    this.file = file;
    this.spare = spare;
    this.signSets = signSets;
    this.symbolic = symbolFont(name);
    ({ own: this.ownSigns, borrowed: this.borrowedSigns } = signHabits(file, name.trim().toLowerCase(), table !== undefined));
    this.pdf = pdf;
    this.font = font;
    this.proxied = table !== undefined;
    if (table) {
      this.table = new Map();
      for (const pair of table.widths.split(' ')) {
        const [code, width] = pair.split(':');
        this.table.set(parseInt(code, 36), parseInt(width, 36) / table.unitsPerEm);
      }
      for (const entry of table.kerning ? table.kerning.split(' ') : []) {
        const [lefts, rights, value] = entry.split(':');
        const characters = (codes: string) => codes.split(',').map((code) => String.fromCodePoint(parseInt(code, 36)));
        for (const left of characters(lefts)) for (const right of characters(rights)) this.kerns.set(left + right, parseInt(value, 36) / table.unitsPerEm);
      }
      metrics = { ascent: table.ascent, descent: table.descent };
    }
    this.tableKerning = table !== undefined;
    const unit = font.unitsPerEm;
    const winAscent = font['OS/2']?.winAscent;
    const winDescent = font['OS/2']?.winDescent;
    // Word measures lines the way GDI does: the Windows ascent and descent,
    // plus whatever of the typographic line gap they do not already cover.
    this.ascent = metrics?.ascent ?? (winAscent ?? font.ascent) / unit;
    this.descent = metrics?.descent ?? (winDescent ?? -font.descent) / unit;
    const typographic = (font.ascent - font.descent) / unit;
    this.leading = metrics ? 0 : Math.max(0, font.lineGap / unit - (this.ascent + this.descent - typographic));
    const os2 = font['OS/2'];
    // Word moves a script as far as the font asks, but never out of the line:
    // its top stays under the line's, its bottom above the line's.
    const script = (os2?.ySuperscriptYSize || 0.65 * unit) / unit;
    this.scripts = table?.scripts ?? {
      size: script,
      up: Math.min((os2?.ySuperscriptYOffset || 0.35 * unit) / unit, this.ascent * (1 - script) + this.leading),
      down: Math.min((os2?.ySubscriptYOffset || 0.14 * unit) / unit, this.descent * (1 - script)),
    };
    this.underlinePosition = -font.underlinePosition / unit;
    this.underlineThickness = font.underlineThickness / unit;
    this.rules = rules ?? { underline: this.underlinePosition, underlineWidth: this.underlineThickness, strike: 0.2588, strikeWidth: 0.0498 };
  }

  /** Single line height at a size: what Word calls one line. */
  lineHeight(size: number): number {
    return (this.ascent + this.descent + this.leading) * size;
  }

  /**
   * Size and rise of a superscript (or, `below`, a subscript) in text of a
   * size. Measured in eight fonts at 14 sizes: within half a point of Word.
   */
  script(full: number, below: boolean): { size: number; rise: number } {
    return { size: halfPoint(full * this.scripts.size), rise: below ? -halfPoint(full * this.scripts.down) : halfPoint(full * this.scripts.up) };
  }

  has(code: number): boolean {
    return this.font.hasGlyphForCodePoint(code) || (this.spare?.has(code) ?? false);
  }

  /** The sign Word borrows from another font for a character the original of this one lacks. */
  private borrowed(code: number): Sign | undefined {
    if (code < 0x2000 || this.ownSigns.has(code) || (this.has(code) && !this.borrowedSigns.has(code))) return undefined;
    return signOf(code);
  }

  /** How to draw a character neither this font nor its spare has a glyph for. */
  private sign(code: number): SignPart[] | null {
    // The open fonts' ⇔ is a stunted one.
    if (code < 0x2000 || !this.signSets || (this.has(code) && !(code === 0x21d4 && this.borrowedSigns.has(code)))) return null;
    let parts = this.signs.get(code);
    if (parts === undefined && this.symbolic?.width(code) !== undefined) {
      parts = this.symbolic.draw(code, this, this.signSets());
      this.signs.set(code, parts);
    } else if (parts === undefined) {
      const width = this.ownSigns.get(code) ?? signOf(code)?.width;
      parts = (width !== undefined && drawSign(code, width, this, this.signSets())) || null;
      this.signs.set(code, parts);
    }
    return parts;
  }

  /** Whether the character can be shown at all: as a glyph or as a sign. */
  shows(code: number): boolean {
    return this.has(code) || this.sign(code) !== null;
  }

  /** How far text reaches above and below its baseline as its line sees it, per em: signs count as their lender's. */
  reach(text: string): { ascent: number; descent: number } {
    let ascent = this.ascent + this.leading;
    let descent = this.descent;
    if (!this.symbolic && /[^\0-\u1fff]/.test(text)) {
      for (const character of text) {
        const lender = this.borrowed(character.codePointAt(0)!)?.lender;
        if (lender) [ascent, descent] = [Math.max(ascent, lender.ascent), Math.max(descent, lender.descent)];
      }
    }
    return { ascent, descent };
  }

  /**
   * The font that draws a character: this one, or the spare for a character
   * it lacks or draws poorly.
   */
  private drawer(code: number): Face {
    if (!this.spare) return this;
    let spared = this.spared.get(code);
    if (spared === undefined) {
      spared = this.spare.has(code) && (!this.font.hasGlyphForCodePoint(code) || SPARE_SIGNS.has(String.fromCodePoint(code)));
      this.spared.set(code, spared);
    }
    return spared ? this.spare : this;
  }

  /** Text in pieces, each with the font that draws it, or the parts of a sign. An accent keeps its letter with it. */
  pieces(text: string): { text: string; face: Face; parts?: SignPart[] }[] {
    if (this.signSets && /[^\0-\u1fff]/.test(text)) {
      const out: { text: string; face: Face; parts?: SignPart[] }[] = [];
      let plain = '';
      for (const character of text) {
        const parts = this.sign(character.codePointAt(0)!);
        if (!parts) {
          plain += character;
          continue;
        }
        if (plain) out.push(...this.glyphPieces(plain));
        plain = '';
        out.push({ text: character, face: this, parts });
      }
      if (out.length > 0) return plain ? [...out, ...this.glyphPieces(plain)] : out;
    }
    return this.glyphPieces(text);
  }

  private glyphPieces(text: string): { text: string; face: Face }[] {
    if (!this.spare) return [{ text, face: this }];
    const out: { text: string; face: Face }[] = [];
    for (const cluster of text.match(/\P{M}\p{M}*|\p{M}+/gu) ?? []) {
      const codes = [...cluster].map((character) => character.codePointAt(0)!);
      const face = codes.some((code) => this.drawer(code) !== this) && codes.every((code) => this.spare!.has(code)) ? this.spare : this;
      const last = out[out.length - 1];
      if (last?.face === face) last.text += cluster;
      else out.push({ text: cluster, face });
    }
    return out;
  }

  /** The box a character's ink fills around its origin, per em. */
  extent(code: number): { left: number; right: number; top: number; bottom: number } {
    const drawer = this.drawer(code);
    if (drawer !== this) return drawer.extent(code);
    const box = this.font.glyphForCodePoint(code).bbox ?? { minX: 0, minY: -0.21 * this.font.unitsPerEm, maxX: 0.7 * this.font.unitsPerEm, maxY: 0.7 * this.font.unitsPerEm };
    const unit = this.font.unitsPerEm;
    return { left: box.minX / unit, right: box.maxX / unit, top: box.maxY / unit, bottom: box.minY / unit };
  }

  /** Kerning between two characters, per em (negative: closer). */
  kern(left: string, right: string): number {
    const pair = left + right;
    let value = this.kerns.get(pair);
    if (value === undefined) {
      value = 0;
      if (!this.tableKerning) {
        try {
          const run = this.font.layout(pair, ['kern']);
          if (run.glyphs.length === 2) value = (run.positions[0].xAdvance - run.glyphs[0].advanceWidth) / this.font.unitsPerEm;
        } catch {
          value = 0;
        }
      }
      this.kerns.set(pair, value);
    }
    return value;
  }

  /**
   * Advance width in points. Without kerning — what Word does, and what the
   * PDF shows — unless `kerning`, as PowerPoint sets text above a size.
   */
  width(text: string, size: number, kerning = false): number {
    if (kerning) {
      const characters = [...text];
      let adjust = 0;
      for (let index = 1; index < characters.length; index++) adjust += this.kern(characters[index - 1], characters[index]);
      return this.width(text, size) + adjust * size;
    }
    let ems = 0;
    for (const character of text) {
      const code = character.codePointAt(0) ?? 0;
      ems += this.symbolic?.width(code === 0x20 ? 0xf020 : code) ?? this.ownSigns.get(code) ?? this.table?.get(code) ?? this.borrowed(code)?.width ?? this.drawer(code).advance(code);
    }
    return ems * size;
  }

  /** Width of the glyphs actually drawn: differs from width() for a look-alike. */
  drawnWidth(text: string, size: number): number {
    let ems = 0;
    for (const character of text) {
      const code = character.codePointAt(0) ?? 0;
      ems += this.sign(code) ? this.width(character, 1) : this.drawer(code).advance(code);
    }
    return ems * size;
  }

  /** Advance width of this font's own glyph, per em. */
  private advance(code: number): number {
    let advance = this.widths.get(code);
    if (advance === undefined) {
      advance = this.font.glyphForCodePoint(this.font.hasGlyphForCodePoint(code) ? code : 0x3f).advanceWidth / this.font.unitsPerEm;
      this.widths.set(code, advance);
    }
    return advance;
  }
}

export class FontSet {
  private readonly faces = new Map<string, Promise<Face>>();
  /** One download and one embedding per file, however many faces share it. */
  private readonly files = new Map<string, Promise<{ data: Uint8Array; font: FontkitFont; pdf: PDFFont }>>();

  private symbolFace?: Face;
  private signSets?: Face[];

  private readonly pdf: PDFDocument;
  private readonly load: FontLoader;
  private readonly fontkit: Fontkit;

  constructor(pdf: PDFDocument, load: FontLoader, fontkit: Fontkit) {
    this.pdf = pdf;
    this.load = load;
    this.fontkit = fontkit;
  }

  /**
   * The Symbol font every PDF reader brings along: the mathematical signs
   * the bundled fonts lack (∈, ∀, ⇒, …). Nothing is downloaded or embedded.
   */
  symbols(): Face {
    this.symbolFace ??= this.standard(StandardFonts.Symbol);
    return this.symbolFace;
  }

  /**
   * Once everything is drawn: says which characters the codes of the PDF's
   * own symbol fonts stand for. Without it some readers copy ✓ as "3".
   */
  async finish(): Promise<void> {
    for (const { pdf: font } of new Set([...(this.symbolFace ? [this.symbolFace] : []), ...(this.signSets ?? [])])) {
      const pairs = font.getCharacterSet().map((code) => [font.encodeText(String.fromCodePoint(code)).asString(), code.toString(16).padStart(4, '0')]);
      const blocks: string[] = [];
      for (let at = 0; at < pairs.length; at += 100) {
        const block = pairs.slice(at, at + 100).map(([from, to]) => `<${from}> <${to}>`);
        blocks.push(`${block.length} beginbfchar\n${block.join('\n')}\nendbfchar`);
      }
      await font.embed();
      const map = `/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CMapName /Signs def\n/CMapType 2 def\n1 begincodespacerange\n<00> <ff>\nendcodespacerange\n${blocks.join('\n')}\nendcmap\nend\nend`;
      const { context } = this.pdf;
      context.lookup(font.ref, PDFDict).set(PDFName.of('ToUnicode'), context.register(context.flateStream(map)));
    }
  }

  private standard(name: StandardFonts): Face {
    const pdf = this.pdf.embedStandardFont(name);
    const known = new Set(pdf.getCharacterSet());
    return new Face(name, pdf, {
      unitsPerEm: 1000,
      ascent: 1010,
      descent: -293,
      lineGap: 0,
      underlinePosition: -100,
      underlineThickness: 50,
      hasGlyphForCodePoint: (code) => known.has(code),
      glyphForCodePoint: (code) => ({ id: code, advanceWidth: known.has(code) ? pdf.widthOfTextAtSize(String.fromCodePoint(code), 1000) : 0 }),
      layout: () => ({ positions: [], glyphs: [] }),
    });
  }

  get(name: string | undefined, bold: boolean, italic: boolean): Promise<Face> {
    const file = fileFor(name, bold, italic);
    const metrics = symbolMetrics(name);
    const table = widthTable(name, bold, italic);
    const key = metrics || table ? file + '|' + (name ?? '').trim().toLowerCase() : file;
    let face = this.faces.get(key);
    if (!face) {
      face = (async () => {
        const spareFile = spareFor(file);
        const [{ font, pdf }, spare] = await Promise.all([this.open(file), spareFile ? this.open(spareFile) : undefined]);
        return new Face(file, pdf, font, metrics, table, ruleMetrics(name, file, bold, italic), spare && new Face(spareFile!, spare.pdf, spare.font), name, () => (this.signSets ??= [this.symbols(), this.standard(StandardFonts.ZapfDingbats)]));
      })();
      this.faces.set(key, face);
    }
    return face;
  }

  private open(file: string) {
    let loaded = this.files.get(file);
    if (!loaded) {
      loaded = (async () => {
        const data = await this.load(file);
        const font = this.fontkit.create(data);
        // Ligatures off: the widths above are per character, and a ligature
        // glyph would make the drawn text narrower than the measured text.
        const pdf = await this.pdf.embedFont(data, {
          // pdf-lib's subsetter drops Carlito's composite glyphs — whole words
          // render as blanks — so it is embedded whole. The others subset fine.
          subset: !file.startsWith('Carlito'),
          features: { liga: false, clig: false, calt: false, dlig: false, kern: false },
        });
        return { data, font, pdf };
      })();
      this.files.set(file, loaded);
    }
    return loaded;
  }
}
