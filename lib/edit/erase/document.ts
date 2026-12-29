/**
 * Takes what lies in some areas of a PDF out of the file. Runs in the engine's
 * worker.
 *
 * The page's own drawing is one place where it may be. Comments and form
 * fields, the outline for screen readers, bookmarks, the file's description,
 * and earlier versions of the file are others.
 */

import {
  PDFArray, type PDFContext, PDFDict, PDFHexString, PDFName, type PDFDocument, PDFNumber, type PDFObject, type PDFPage, PDFRawStream, PDFRef, PDFStream, PDFString,
} from 'pdf-lib';
import type { PageGeometry } from '../geometry';
import { areaOf, type ErasedPage } from './areas';
import { contentWithout, type Eraser, Names } from './content';
import type { Area } from './pictures';
import { bounds, grown, overlap } from './shapes';
import { contentsOf, name, numberIn, numbersIn } from './streams';
import { isName, operations } from './tokens';

/**
 * Returns the pages that cannot be done for certain. Those need a picture of
 * the page, a JPEG with the areas already painted over, which then replaces
 * everything on it.
 */
export async function eraseAreas(pdf: PDFDocument, pages: ErasedPage[], pictures: Record<number, Uint8Array>, words: string[], onProgress?: (done: number, total: number) => void): Promise<number[]> {
  const { context } = pdf;
  const failed: number[] = [];
  const hurt = new Map<PDFRef, Set<number> | 'all'>();
  const gone = new Set<PDFRef>();

  for (const [done, { index, geometry, areas: boxes }] of pages.entries()) {
    const page = pdf.getPage(index);
    const areas = boxes.map((box) => areaOf(box, geometry));
    if (pictures[index]) {
      await asPicture(pdf, page, geometry, pictures[index]);
      hurt.set(page.ref, 'all');
    } else {
      const eraser: Eraser = { context, areas, tags: [], hurt: new Set(), count: 0 };
      try {
        const names = new Names(context, page.node.Resources());
        const changed = await contentWithout(pageContents(page), names, eraser);
        if (changed) {
          page.node.set(name('Contents'), context.register(context.flateStream(changed)));
          page.node.set(name('Resources'), names.dict);
        }
        hurt.set(page.ref, eraser.hurt);
      } catch {
        failed.push(index);
        continue;
      }
    }
    for (const ref of withoutAnnotations(page, areas)) gone.add(ref);
    for (const key of ['Thumb', 'PieceInfo', 'Metadata']) page.node.delete(name(key));
    onProgress?.(done + 1, pages.length);
  }
  if (failed.length > 0) return failed;

  withoutFields(pdf, gone);
  withoutStructure(pdf, hurt, gone);
  withoutWords(pdf, words);
  // Titles and authors were not on the page, but tell of what was.
  context.trailerInfo.Info = undefined;
  for (const key of ['Metadata', 'PieceInfo']) pdf.catalog.delete(name(key));
  for (const ref of gone) context.delete(ref);
  withoutUnused(pdf);
  collect(context);
  return [];
}

/** One after the other, as they are drawn: an instruction may start in one stream and end in the next. */
export function pageContents(page: PDFPage): Uint8Array {
  const contents = page.node.lookup(name('Contents'));
  const parts = contents instanceof PDFArray ? Array.from({ length: contents.size() }, (_, index) => contentsOf(contents.lookup(index))) : [contentsOf(contents)];
  const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length + 1, 0)).fill(10);
  let at = 0;
  for (const part of parts) {
    out.set(part, at);
    at += part.length + 1;
  }
  return out;
}

async function asPicture(pdf: PDFDocument, page: PDFPage, { view: [x0, y0, x1, y1] }: PageGeometry, data: Uint8Array): Promise<void> {
  const image = await pdf.embedJpg(data);
  await image.embed();
  const { context } = pdf;
  page.node.set(name('Resources'), context.obj({ XObject: { Halaman: image.ref } }));
  page.node.set(name('Contents'), context.register(context.flateStream(`q ${x1 - x0} 0 0 ${y1 - y0} ${x0} ${y0} cm /Halaman Do Q`)));
  page.node.delete(name('StructParents'));
}

/* ==========================================================================
   Comments, links and form fields
   ========================================================================== */

/** Takes the ones an area touches off the page, whole, and returns them. */
function withoutAnnotations(page: PDFPage, areas: Area[]): PDFRef[] {
  const list = page.node.lookup(name('Annots'));
  if (!(list instanceof PDFArray)) return [];
  const all = list.asArray().map((entry, index) => ({ entry, dict: list.lookup(index) }));
  const out = new Set<PDFObject>();
  for (const { entry, dict } of all) {
    if (!(dict instanceof PDFDict) || dict.lookup(name('Subtype')) === name('Popup')) continue;
    const rect = numbersIn(dict.lookup(name('Rect')));
    if (rect.length !== 4) continue;
    const box = bounds([[rect[0], rect[1]], [rect[2], rect[3]]]);
    if (areas.some((area) => overlap(grown(box, 0.01), grown(area, -1)))) out.add(entry);
  }
  // The window of a comment, and the replies to it, repeat it.
  for (let before = -1; before !== out.size; ) {
    before = out.size;
    for (const { entry, dict } of all) {
      if (dict instanceof PDFDict && ['Parent', 'IRT'].some((key) => dict.get(name(key)) instanceof PDFRef && dict.lookup(name('Subtype')) !== name('Widget') && out.has(dict.get(name(key))!))) out.add(entry);
    }
  }
  if (out.size === 0) return [];
  page.node.set(name('Annots'), page.doc.context.obj(all.filter(({ entry }) => !out.has(entry)).map(({ entry }) => entry)));
  return [...out].filter((entry) => entry instanceof PDFRef);
}

function withoutFields(pdf: PDFDocument, gone: Set<PDFRef>): void {
  const form = pdf.catalog.lookup(name('AcroForm'));
  if (!(form instanceof PDFDict)) return;
  // The same form once more, in another language, with every answer in it.
  form.delete(name('XFA'));
  const seen = new Set<PDFObject>();

  /** The list without what is gone, and without fields that have nothing left to show. */
  const left = (list: PDFArray): PDFObject[] =>
    list.asArray().filter((entry, index) => {
      if (gone.has(entry as PDFRef)) return false;
      const field = list.lookup(index);
      if (!(field instanceof PDFDict) || seen.has(field)) return true;
      seen.add(field);
      const kids = field.lookup(name('Kids'));
      if (!(kids instanceof PDFArray) || kids.size() === 0) return true;
      const rest = left(kids);
      if (rest.length === kids.size()) return true;
      if (rest.length === 0) {
        if (entry instanceof PDFRef) gone.add(entry);
        return false;
      }
      field.set(name('Kids'), pdf.context.obj(rest));
      return true;
    });
  for (const key of ['Fields', 'CO']) {
    const list = form.lookup(name(key));
    if (list instanceof PDFArray) form.set(name(key), pdf.context.obj(left(list)));
  }
}

/* ==========================================================================
   The outline for screen readers, and bookmarks
   ========================================================================== */

/** Its entries may say in words what a picture or a stretch of text shows. */
export function withoutStructure(pdf: PDFDocument, hurt: Map<PDFRef, Set<number> | 'all'>, gone: Set<PDFRef>): void {
  const root = pdf.catalog.lookup(name('StructTreeRoot'));
  if (!(root instanceof PDFDict)) return;
  const seen = new Set<PDFDict>();
  const isHurt = (page: PDFObject | undefined, number: number) => {
    const numbers = page instanceof PDFRef ? hurt.get(page) : undefined;
    return numbers === 'all' || Boolean(numbers?.has(number));
  };

  /** Whether something in it was erased. The tree may be deep, so it is not walked by recursion. */
  const order: { dict: PDFDict; page: PDFObject | undefined; parent: PDFDict | null }[] = [];
  const waiting: typeof order = [{ dict: root, page: undefined, parent: null }];
  const touched = new Set<PDFDict>();
  while (waiting.length > 0) {
    const entry = waiting.pop()!;
    const { dict } = entry;
    if (seen.has(dict)) continue;
    seen.add(dict);
    order.push(entry);
    const page = dict.get(name('Pg')) ?? entry.page;
    const kids = dict.lookup(name('K'));
    const list = kids instanceof PDFArray ? kids.asArray() : dict.has(name('K')) ? [dict.get(name('K'))!] : [];
    const rest = list.filter((entryOf) => {
      const kid = pdf.context.lookup(entryOf);
      if (kid instanceof PDFNumber) {
        if (isHurt(page, kid.asNumber())) touched.add(dict);
      } else if (kid instanceof PDFDict) {
        if (kid.lookup(name('Type')) === name('OBJR')) {
          if (!gone.has(kid.get(name('Obj')) as PDFRef)) return true;
          touched.add(dict);
          return false;
        }
        const number = numberIn(kid, 'MCID');
        if (number === undefined) waiting.push({ dict: kid, page, parent: dict });
        else if (isHurt(kid.get(name('Pg')) ?? page, number)) touched.add(dict);
      }
      return true;
    });
    if (rest.length !== list.length) dict.set(name('K'), pdf.context.obj(rest));
  }
  for (const { dict, parent } of order.reverse()) {
    if (!touched.has(dict)) continue;
    if (parent) touched.add(parent);
    for (const key of ['ActualText', 'Alt', 'E', 'T']) dict.delete(name(key));
  }
}

const plain = (text: string) => text.normalize('NFKC').toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '');

/** Bookmarks that repeat something that was erased lose their title. */
function withoutWords(pdf: PDFDocument, words: string[]): void {
  const erased = words.map(plain).filter((word) => word.length > 2);
  const first = pdf.catalog.lookup(name('Outlines'));
  if (erased.length === 0 || !(first instanceof PDFDict)) return;
  const seen = new Set<PDFDict>();
  const waiting = [first];
  while (waiting.length > 0) {
    const entry = waiting.pop()!;
    if (seen.has(entry)) continue;
    seen.add(entry);
    const title = entry.lookup(name('Title'));
    if (title instanceof PDFString || title instanceof PDFHexString) {
      const text = plain(title.decodeText());
      if (text.length > 2 && erased.some((word) => (word.length > 3 && text.includes(word)) || word.includes(text))) entry.set(name('Title'), PDFHexString.fromText('…'));
    }
    for (const key of ['First', 'Next']) {
      const next = entry.lookup(name(key));
      if (next instanceof PDFDict) waiting.push(next);
    }
  }
}

/* ==========================================================================
   What is still in the file, though nothing shows it
   ========================================================================== */

const LISTS = ['XObject', 'Properties', 'Pattern'];

/**
 * Pages may list pictures they do not draw, often the same list for all of
 * them. The original of a picture that was painted over would live on there.
 */
function withoutUnused(pdf: PDFDocument): void {
  const seen = new Set<PDFObject>();
  const shared = new Set<PDFDict>();

  const trim = (resources: PDFDict, contents: Uint8Array[]): PDFDict | null => {
    const used = new Set<string>();
    const forms = new Set<PDFObject>();
    const waiting = [...contents];
    try {
      while (waiting.length > 0) {
        for (const { args } of operations(waiting.pop()!)) for (const value of args) if (isName(value)) used.add(PDFName.of(value.name).toString());
        // A form without a list of its own draws from the one of its page.
        for (const { value, key } of listed(resources, 'XObject')) {
          if (!(value instanceof PDFRawStream) || !used.has(key) || forms.has(value) || value.dict.lookup(name('Subtype')) !== name('Form')) continue;
          forms.add(value);
          const own = value.dict.lookup(name('Resources'));
          if (!(own instanceof PDFDict)) waiting.push(contentsOf(value));
          else if (!seen.has(value)) {
            seen.add(value);
            const less = trim(own, [contentsOf(value)]);
            if (less) value.dict.set(name('Resources'), less);
          }
        }
      }
      for (const { value } of listed(resources, 'Font')) {
        const letters = value instanceof PDFDict && !value.has(name('Resources')) ? value.lookup(name('CharProcs')) : undefined;
        if (letters instanceof PDFDict) for (const key of letters.keys()) for (const { args } of operations(contentsOf(letters.lookup(key)))) for (const one of args) if (isName(one)) used.add(PDFName.of(one.name).toString());
      }
    } catch {
      // What it draws cannot be read, so all of it stays.
      return null;
    }
    let less: PDFDict | null = null;
    for (const kind of LISTS) {
      const list = resources.lookup(name(kind));
      if (!(list instanceof PDFDict) || list.keys().every((key) => used.has(key.toString()))) continue;
      const own = list.clone(pdf.context);
      for (const key of list.keys()) if (!used.has(key.toString())) own.delete(key);
      less ??= resources.clone(pdf.context);
      less.set(name(kind), own);
    }
    return less;
  };

  for (const page of pdf.getPages()) {
    const resources = page.node.Resources();
    if (!resources) continue;
    let contents: Uint8Array[] = [];
    try {
      contents = [pageContents(page)];
    } catch {
      page.node.set(name('Resources'), resources);
      continue;
    }
    page.node.set(name('Resources'), trim(resources, contents) ?? resources);
    // Now that each page has its own, the one they shared can go.
    for (let parent = page.node.Parent(); parent; parent = parent.Parent()) shared.add(parent);
  }
  for (const parent of shared) parent.delete(name('Resources'));
}

function listed(resources: PDFDict, kind: string): { key: string; value: PDFObject | undefined }[] {
  const list = resources.lookup(name(kind));
  return list instanceof PDFDict ? list.keys().map((key) => ({ key: key.toString(), value: list.lookup(key) })) : [];
}

/** Drops every object that nothing points to: what was replaced, and earlier versions of the file. */
export function collect(context: PDFContext): void {
  const reached = new Set<PDFRef>();
  const waiting: (PDFObject | undefined)[] = [context.trailerInfo.Root, context.trailerInfo.Info, context.trailerInfo.ID];
  while (waiting.length > 0) {
    const object = waiting.pop();
    if (object instanceof PDFRef) {
      if (reached.has(object)) continue;
      reached.add(object);
      waiting.push(context.lookup(object));
    } else if (object instanceof PDFDict) waiting.push(...object.values());
    else if (object instanceof PDFArray) waiting.push(...object.asArray());
    else if (object instanceof PDFStream) waiting.push(object.dict);
  }
  for (const [ref] of context.enumerateIndirectObjects()) if (!reached.has(ref)) context.delete(ref);
}
