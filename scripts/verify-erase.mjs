/**
 * Exercises "Hapus isi" of Edit PDF: whether what lay in an area is really out
 * of the file, everywhere it may have been, and the rest still where it was.
 *
 * Run: npm run verify:erase
 */
import { createCanvas, loadImage } from '@napi-rs/canvas';
import {
  concatTransformationMatrix, decodePDFRawStream, degrees, PDFArray, PDFDict, PDFDocument, PDFHexString, PDFName, PDFRawStream, PDFString, StandardFonts,
} from 'pdf-lib';
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import { areaOf } from '../lib/edit/erase/areas.ts';
import { isClean, wordsIn } from '../lib/edit/erase/leftovers.ts';
import { covers, lineWithout, ringWithout } from '../lib/edit/erase/shapes.ts';
import { operations } from '../lib/edit/erase/tokens.ts';
import { lettersOf } from '../lib/edit/letters.ts';
import { stacked } from '../lib/edit/marks.ts';
import { erase } from '../lib/pdf/worker.ts';

let failures = 0;

function check(label, actual, expected) {
  const ok = JSON.stringify(actual) === JSON.stringify(expected);
  console.log(`${ok ? '  PASS' : '  FAIL'}  ${label}`);
  if (!ok) {
    console.log(`        expected ${JSON.stringify(expected)}`);
    console.log(`        actual   ${JSON.stringify(actual)}`);
    failures++;
  }
}

function checkThat(label, condition, detail = '') {
  console.log(`${condition ? '  PASS' : '  FAIL'}  ${label}`);
  if (!condition) {
    failures++;
    if (detail) console.log(`        ${detail}`);
  }
}

/* What a worker in the browser has, and Node does not. */
globalThis.createImageBitmap = async (blob) => Object.assign(await loadImage(Buffer.from(await blob.arrayBuffer())), { close() {} });
globalThis.OffscreenCanvas = class {
  constructor(width, height) {
    const canvas = createCanvas(width, height);
    return Object.assign(canvas, { convertToBlob: async () => new Blob([canvas.toBuffer('image/jpeg', 92)]) });
  }
};

const N = (text) => PDFName.of(text);
const open = (bytes) => pdfjs.getDocument({ data: bytes.slice(), verbosity: 0, standardFontDataUrl: `${new URL('../node_modules/pdfjs-dist/standard_fonts/', import.meta.url).pathname.replace(/^\/(?=\w:)/, '')}` }).promise;

async function geometryOf(doc, number) {
  const page = await doc.getPage(number);
  const { width, height } = page.getViewport({ scale: 1 });
  return { view: [...page.view], rotate: page.rotate, userUnit: page.userUnit, width, height };
}

/** Erases areas given as `[x, y, w, h]` from the top left of a page as shown. */
async function without(pdf, areas, { index = 0, color = '#000000', pictures = {}, words } = {}) {
  const source = pdf instanceof Uint8Array ? pdf : await pdf.save();
  const before = await open(source);
  const geometry = await geometryOf(before, index + 1);
  const page = { index, geometry, areas: areas.map(([x, y, w, h]) => ({ x, y, w, h, color })) };
  const placed = page.areas.map((area) => areaOf(area, geometry));
  const letters = await lettersOf(await before.getPage(index + 1), pdfjs.OPS);
  const { bytes, failed } = await erase(source.slice().buffer, [page], pictures, words ?? wordsIn(letters, placed));
  if (!bytes) return { failed };
  const after = await open(bytes);
  const left = await lettersOf(await after.getPage(index + 1), pdfjs.OPS);
  return { bytes, failed, doc: after, clean: isClean(letters, left, placed), text: left.map((letter) => letter.text).join('') };
}

/** Everything a file says, unpacked, with strings also spelled out. */
async function everything(bytes) {
  const pdf = await PDFDocument.load(bytes, { updateMetadata: false });
  const out = [];
  for (const [, object] of pdf.context.enumerateIndirectObjects()) {
    out.push(object instanceof PDFRawStream ? object.dict.toString() : object.toString());
    if (object instanceof PDFRawStream) {
      try {
        out.push(Buffer.from(decodePDFRawStream(object).decode()).toString('latin1'));
      } catch {
        out.push(Buffer.from(object.contents).toString('latin1'));
      }
    }
  }
  const all = out.join('\n');
  const spelled = [...all.matchAll(/<([\da-fA-F\s]{4,})>/g)].map(([, digits]) => Buffer.from(digits.replace(/\s/g, ''), 'hex').toString('latin1').replaceAll('\0', ''));
  return `${all}\n${spelled.join('\n')}`;
}
const has = async (bytes, words) => (await everything(bytes)).includes(words);

async function draw(doc, number, scale = 2) {
  const page = await doc.getPage(number);
  const viewport = page.getViewport({ scale });
  const canvas = createCanvas(Math.round(viewport.width), Math.round(viewport.height));
  const context = canvas.getContext('2d');
  context.fillStyle = '#ffffff';
  context.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvas, canvasContext: context, viewport }).promise;
  return (x, y) => [...context.getImageData(Math.floor(x * scale), Math.floor(y * scale), 1, 1).data.slice(0, 3)];
}
const like = (a, b, slack = 30) => a.every((value, index) => Math.abs(value - b[index]) <= slack);

/** A page of 400 by 300 with instructions written by hand. */
async function page(contents, fill = () => ({})) {
  const pdf = await PDFDocument.create();
  const sheet = pdf.addPage([400, 300]);
  const helvetica = await pdf.embedFont(StandardFonts.Helvetica);
  await helvetica.embed();
  sheet.node.set(N('Resources'), pdf.context.obj({ Font: { F1: helvetica.ref }, ...fill(pdf, sheet, helvetica) }));
  sheet.node.set(N('Contents'), pdf.context.register(pdf.context.flateStream(contents)));
  return pdf;
}
const stream = (pdf, data, dict) => pdf.context.register(pdf.context.flateStream(data, dict));

/* ============================================================== letters */
console.log('\nHuruf');
{
  const line = 'BT /F1 12 Tf 40 200 Td (Nama: Budi Santoso) Tj ET';
  const one = await without(await page(line), [[78, 88, 24, 14]]);
  check('hanya huruf di area yang hilang', [one.text, one.clean, one.failed], ['Nama: Santoso', true, []]);
  check('hurufnya tidak ada lagi di berkas', [await has(one.bytes, 'Budi'), await has(one.bytes, 'Santoso')], [false, true]);

  const spaced = await without(await page('BT /F1 12 Tf 3 Tc 7 Tw 80 Tz 2 Ts 40 200 Td [(Na) -300 (ma: Budi) 120 ( Santoso)] TJ (Akhir) Tj ET'), [[93, 80, 28, 22]]);
  checkThat('spasi, lebar, dan jarak huruf ikut dihitung', spaced.clean && spaced.text.replaceAll(' ', '') === 'Nama:SantosoAkhir', spaced.text);

  const quotes = await without(await page("BT /F1 12 Tf 14 TL 40 200 Td (Baris satu) Tj (Rahasia dua) ' 2 1 (Baris tiga) \" (Baris empat) ' ET"), [[38, 104, 80, 10]]);
  check("operator ' dan \" tetap pindah baris", [quotes.clean, quotes.text], [true, 'Baris satuBaris tigaBaris empat']);

  const scaled = await without(await page('q 2 0 0 2 10 20 cm BT /F1 1 Tf 0 6 -6 0 50 20 Tm (TEGAK) Tj ET Q'), [[90, 210, 30, 26]]);
  checkThat('teks tegak yang diskala', scaled.clean && scaled.text.length < 5 && scaled.text.length > 0, scaled.text);

  const near = await without(await page('BT /F1 12 Tf 14 TL 40 200 Td (gajah) Tj T* (Rahasia) Tj T* (Itik) Tj ET'), [[30, 101, 100, 14]]);
  check('baris di atas dan di bawahnya tidak ikut', near.text, 'gajahItik');

  const hidden = await without(await page('BT /F1 12 Tf 3 Tr 40 200 Td (Lapisan OCR) Tj ET'), [[30, 80, 120, 30]]);
  check('teks tak terlihat dari OCR ikut hilang', [hidden.text, await has(hidden.bytes, 'Lapisan')], ['', false]);

  const turned = await page(line);
  turned.getPage(0).setRotation(degrees(90));
  turned.getPage(0).setCropBox(20, 30, 300, 250);
  // Shown turned to the right: what was at (x, y) is now at (y - 30, x - 20).
  const lying = await without(turned, [[168, 58, 14, 24]]);
  check('halaman terputar dan terpotong', [lying.text, lying.clean], ['Nama: Santoso', true]);

  const wide = await page('', (pdf) => {
    const inner = pdf.context.obj({ Type: 'Font', Subtype: 'CIDFontType2', BaseFont: 'Uji', CIDSystemInfo: { Registry: PDFString.of('Adobe'), Ordering: PDFString.of('Identity'), Supplement: 0 }, DW: 500, W: [1, [1000, 250], 5, 9, 750] });
    const map = '/CIDInit /ProcSet findresource begin 1 begincodespacerange <00> <7f> endcodespacerange 1 begincodespacerange <8000> <ffff> endcodespacerange 2 begincidrange <41> <42> 1 <8001> <8005> 5 endcidrange endcmap';
    return { Font: { F2: pdf.context.register(pdf.context.obj({ Type: 'Font', Subtype: 'Type0', BaseFont: 'Uji', Encoding: stream(pdf, map, { Type: 'CMap' }), DescendantFonts: [pdf.context.register(inner)] })) } };
  });
  // Widths 10, 2.5, 7.5, 7.5: the third letter starts at 52.5.
  wide.getPage(0).node.set(N('Contents'), stream(wide, 'BT /F2 10 Tf 40 200 Td <4142800180024142> Tj ET'));
  const mixed = await without(wide, [[53, 90, 6, 12]], { words: [] });
  const kept = (await everything(mixed.bytes)).match(/\[[^\]]*\] TJ/)?.[0];
  check('huruf dengan panjang kode campuran', kept, '[<4142> -750 <80024142>] TJ');
}

/* ================================================== lines and outlines */
console.log('\nGaris dan bidang');
{
  check('garis putus di area', lineWithout([[0, 5], [30, 5]], { x0: 10, y0: 0, x1: 20, y1: 10 }), [[[0, 5], [10, 5]], [[20, 5], [30, 5]]]);
  const outer = [[0, 0], [30, 0], [30, 30], [0, 30]];
  const hole = [[8, 8], [8, 22], [22, 22], [22, 8]];
  const area = { x0: 10, y0: 10, x1: 40, y1: 14 };
  const rest = [outer, hole].flatMap((ring) => ringWithout(ring, area));
  check('lubang tetap lubang sesudah dipotong', [[4, 12], [9, 9], [12, 12], [25, 12], [25, 20]].map((dot) => covers(rest, dot, false)), [true, false, false, false, true]);

  const lines = await without(await page('0 0.5 0 RG 4 w 20 150 m 380 150 l S 0.9 0.9 1 rg 0 0 400 300 re f 1 0 0 rg 100 100 200 100 re f 0 0 1 rg 150 140 m 160 170 200 170 210 140 c h f'), [[140, 120, 120, 50], [280, 120, 60, 50]]);
  const at = await draw(lines.doc, 1);
  checkThat('bidang yang terpotong tepi area dilubangi', like(at(120, 150), [255, 0, 0]) && like(at(290, 145), [230, 230, 255]) && like(at(270, 150), [255, 0, 0]) && like(at(290, 110), [255, 0, 0]), `${at(120, 150)} ${at(290, 145)} ${at(270, 150)} ${at(290, 110)}`);
  checkThat('latar sehalaman dibiarkan utuh', (await everything(lines.bytes)).includes('0 0 400 300 re'));
  checkThat('gambar garis di area hilang dari berkas', !(await everything(lines.bytes)).includes('160 170 200 170'));

  const clip = await without(await page('q 50 50 200 200 re W n 0 1 0 rg 0 0 400 300 re f Q q 20 20 m 200 20 l 200 200 l h W n 1 0 0 rg 0 0 400 300 re f Q'), [[100, 100, 50, 50]]);
  const seen = await draw(clip.doc, 1);
  checkThat('bingkai pemotong tetap berlaku di luar area', like(seen(60, 60), [0, 255, 0]) && like(seen(300, 60), [255, 255, 255]) && like(seen(190, 270), [255, 0, 0]), `${seen(60, 60)} ${seen(300, 60)} ${seen(190, 270)}`);
}

/* ============================================================ pictures */
console.log('\nGambar');
{
  // Red, with "secret" blue pixels in its middle.
  const pixels = new Uint8Array(40 * 30 * 3);
  for (let i = 0; i < pixels.length; i += 3) {
    const [x, y] = [(i / 3) % 40, Math.floor(i / 120)];
    pixels.set(x >= 15 && x < 25 && y >= 10 && y < 20 ? [1, 2, 250] : [250, 3, 4], i);
  }
  const blue = (data) => {
    for (let i = 0; i < data.length; i += 3) if (data[i + 2] > 200) return true;
    return false;
  };
  const imagesIn = async (bytes) => {
    const pdf = await PDFDocument.load(bytes);
    return pdf.context.enumerateIndirectObjects().map(([, object]) => object).filter((object) => object instanceof PDFRawStream && object.dict.get(N('Subtype')) === N('Image'));
  };
  const show = 'q 200 0 0 150 100 75 cm /Im0 Do Q';
  const raw = await page(show, (pdf) => ({ XObject: { Im0: stream(pdf, pixels, { Type: 'XObject', Subtype: 'Image', Width: 40, Height: 30, ColorSpace: 'DeviceRGB', BitsPerComponent: 8 }) } }));
  const area = [170, 120, 60, 60];
  const bitmap = await without(raw, [area], { color: '#00ff00' });
  const left = await imagesIn(bitmap.bytes);
  check('pikselnya diganti, gambar aslinya tidak tertinggal', [left.length, blue(decodePDFRawStream(left[0]).decode())], [1, false]);
  const at = await draw(bitmap.doc, 1);
  checkThat('sisa gambarnya tetap', like(at(120, 100), [250, 3, 4]) && like(at(200, 150), [0, 255, 0]), `${at(120, 100)} ${at(200, 150)}`);

  const canvas = createCanvas(40, 30);
  const brush = canvas.getContext('2d');
  const image = brush.createImageData(40, 30);
  for (let i = 0; i < 1200; i++) image.data.set([...pixels.slice(i * 3, i * 3 + 3), 255], i * 4);
  brush.putImageData(image, 0, 0);
  const photo = await PDFDocument.create();
  photo.addPage([400, 300]).drawImage(await photo.embedJpg(canvas.toBuffer('image/jpeg', 100)), { x: 100, y: 75, width: 200, height: 150 });
  const jpeg = await without(photo, [area], { color: '#ffffff' });
  const [again] = await imagesIn(jpeg.bytes);
  const redrawn = createCanvas(40, 30).getContext('2d');
  redrawn.drawImage(await loadImage(Buffer.from(again.contents)), 0, 0);
  const data = redrawn.getImageData(0, 0, 40, 30).data;
  checkThat('JPEG: isi area hilang, sisanya tetap', (await imagesIn(jpeg.bytes)).length === 1 && data[(15 * 40 + 20) * 4 + 2] > 230 && data[(15 * 40 + 20) * 4] > 230 && data[0] > 220 && data[2] < 40, `${data.slice((15 * 40 + 20) * 4, (15 * 40 + 20) * 4 + 3)}`);

  const inside = await without(raw, [[90, 60, 230, 180]]);
  check('gambar yang seluruhnya di area dibuang', (await imagesIn(inside.bytes)).length, 0);

  const inline = await without(await page('q 80 0 0 80 100 100 cm BI /W 8 /H 8 /BPC 1 /CS /G ID \xaa\x55EI\x55\xaa\x55\xaa EI Q BT /F1 12 Tf 40 20 Td (Sesudah) Tj ET'), [[100, 120, 40, 40]]);
  check('gambar sebaris, dengan EI di dalam datanya', [inline.failed, inline.text, (await imagesIn(inline.bytes)).length], [[], 'Sesudah', 1]);
  const bits = decodePDFRawStream((await imagesIn(inline.bytes))[0]).decode();
  check('piksel satu bit di area menjadi hitam', [bits.length, bits[0], bits[1], bits[4]], [8, 0x0a, 0x05, 0x55]);

  const masked = await page(show, (pdf) => ({
    XObject: {
      Im0: stream(pdf, pixels, { Type: 'XObject', Subtype: 'Image', Width: 40, Height: 30, ColorSpace: 'DeviceRGB', BitsPerComponent: 8, SMask: stream(pdf, new Uint8Array(100).fill(200), { Type: 'XObject', Subtype: 'Image', Width: 10, Height: 10, ColorSpace: 'DeviceGray', BitsPerComponent: 8 }) }),
    },
  }));
  const see = await without(masked, [area]);
  const shades = (await imagesIn(see.bytes)).map((one) => [...decodePDFRawStream(one).decode()]).find((list) => list.length === 100);
  check('bagian tembus pandangnya juga dihapus', [shades[45], shades[0]], [0, 200]);

  // Many pages may carry one list of pictures, whichever of them they draw.
  const shared = await PDFDocument.create();
  const list = shared.context.register(shared.context.obj({ XObject: { Im0: stream(shared, pixels, { Type: 'XObject', Subtype: 'Image', Width: 40, Height: 30, ColorSpace: 'DeviceRGB', BitsPerComponent: 8 }) } }));
  for (const contents of [show, '0 0 m 10 10 l S']) {
    const sheet = shared.addPage([400, 300]);
    sheet.node.set(N('Resources'), list);
    sheet.node.set(N('Contents'), stream(shared, contents));
  }
  const both = await without(shared, [area]);
  check('gambar asli tidak tertinggal di daftar halaman lain', (await imagesIn(both.bytes)).length, 1);
  shared.getPage(1).node.set(N('Contents'), stream(shared, show));
  const twice = await without(shared, [area]);
  check('halaman lain yang memakainya tetap memilikinya', (await imagesIn(twice.bytes)).length, 2);
}

/* ================================================= forms within the page */
console.log('\nIsi bersarang');
{
  const nested = await page('q 1 0 0 1 100 100 cm /Fm0 Do Q q 1 0 0 1 100 200 cm /Fm0 Do Q', (pdf, _, font) => ({
    XObject: { Fm0: stream(pdf, 'BT /F1 12 Tf 10 10 Td (Rahasia) Tj ET', { Type: 'XObject', Subtype: 'Form', BBox: [0, 0, 200, 50], Matrix: [2, 0, 0, 2, 0, 0], Resources: { Font: { F1: font.ref } } }) },
  }));
  const one = await without(nested, [[110, 160, 110, 30]]);
  check('hanya satu dari dua pemakaian yang dihapus', [one.text, one.clean], ['Rahasia', true]);
  const two = await without(nested, [[110, 160, 110, 30], [110, 60, 110, 30]]);
  check('keduanya dihapus, tidak ada yang tertinggal', [two.text, await has(two.bytes, 'Rahasia')], ['', false]);
}

/* ==================================== places other than the page itself */
console.log('\nDi luar gambar halaman');
{
  const pdf = await page('/Span <</MCID 3 /ActualText (Budi Santoso)>> BDC BT /F1 12 Tf 40 200 Td (Budi Santoso) Tj ET EMC /P <</MCID 4>> BDC BT /F1 12 Tf 40 50 Td (Terbuka) Tj ET EMC /Span /MC0 BDC BT /F1 12 Tf 130 200 Td (NIK) Tj ET EMC', (doc) => ({
    Properties: { MC0: { MCID: 5, ActualText: PDFString.of('Nomor Budi') } },
  }));
  const { context } = pdf;
  const sheet = pdf.getPage(0);
  const element = (more) => context.register(context.obj({ Type: 'StructElem', S: 'Span', Pg: sheet.ref, ...more }));
  const secret = element({ K: 3, ActualText: PDFHexString.fromText('Budi Santoso') });
  const open4 = element({ K: 4, Alt: PDFString.of('Tetap ada') });
  const link = context.register(context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [40, 195, 120, 215], A: { S: 'URI', URI: PDFString.of('https://contoh.id/budi') } }));
  const holder = element({ K: [{ Type: 'OBJR', Obj: link }] });
  pdf.catalog.set(N('StructTreeRoot'), context.register(context.obj({ Type: 'StructTreeRoot', K: [element({ Alt: PDFString.of('Surat Budi'), K: [secret, open4, holder] })] })));
  const note = context.register(context.obj({ Type: 'Annot', Subtype: 'Text', Rect: [60, 200, 80, 220], Contents: PDFString.of('Catatan Budi') }));
  const popup = context.register(context.obj({ Type: 'Annot', Subtype: 'Popup', Rect: [300, 10, 390, 60], Parent: note, Contents: PDFString.of('Jendela Budi') }));
  const reply = context.register(context.obj({ Type: 'Annot', Subtype: 'Text', Rect: [300, 100, 320, 120], IRT: note, Contents: PDFString.of('Balasan Budi') }));
  const other = context.register(context.obj({ Type: 'Annot', Subtype: 'Text', Rect: [300, 200, 320, 220], Contents: PDFString.of('Catatan lain') }));
  sheet.node.set(N('Annots'), context.obj([link, note, popup, reply, other]));
  const field = pdf.getForm().createTextField('nama');
  field.setText('Budi Santoso');
  field.addToPage(sheet, { x: 40, y: 170, width: 100, height: 20 });
  const keeps = pdf.getForm().createTextField('kota');
  keeps.setText('Bandung');
  keeps.addToPage(sheet, { x: 40, y: 20, width: 100, height: 20 });
  pdf.catalog.lookup(N('AcroForm'), PDFDict).set(N('XFA'), stream(pdf, '<nama>Budi Santoso</nama>', {}));
  const first = context.register(context.obj({ Title: PDFHexString.fromText('Surat untuk Budi Santoso') }));
  const second = context.register(context.obj({ Title: PDFString.of('Lampiran'), Prev: first }));
  context.lookup(first).set(N('Next'), second);
  pdf.catalog.set(N('Outlines'), context.register(context.obj({ Type: 'Outlines', First: first, Last: second, Count: 2 })));
  pdf.setTitle('Data Budi');
  pdf.catalog.set(N('Metadata'), stream(pdf, '<x:xmpmeta>Budi</x:xmpmeta>', { Type: 'Metadata', Subtype: 'XML' }));
  sheet.node.set(N('PieceInfo'), context.obj({ Uji: { Private: PDFString.of('Budi') } }));
  // As though from an earlier version of the file: nothing points to it.
  stream(pdf, 'BT (Budi versi lama) Tj ET', {});

  const { bytes, text, clean } = await without(await pdf.save(), [[30, 80, 200, 55]]);
  check('teks halaman', [text, clean], ['Terbuka', true]);
  const all = await everything(bytes);
  const line = all.split('\n').find((one) => /budi/i.test(one)) ?? '';
  checkThat('namanya tidak tersisa di mana pun: komentar, tautan, formulir, struktur, penanda, keterangan, versi lama', !/budi/i.test(all), line.slice(0, 200));
  check('yang lain tetap ada', ['Tetap ada', 'Catatan lain', 'Bandung', 'Lampiran', 'Terbuka'].filter((words) => !all.includes(words)), []);
  const saved = await PDFDocument.load(bytes);
  check('kolom formulir yang tersisa', saved.getForm().getFields().map((one) => one.getName()), ['kota']);
  check('urutan bacanya tidak menunjuk ke yang sudah dibuang', saved.getPage(0).node.lookup(N('Annots'), PDFArray).asArray().every((ref) => saved.context.lookup(ref) instanceof PDFDict), true);
}

/* ================================================ what cannot be certain */
console.log('\nYang tidak pasti menjadi gambar');
{
  const tiled = (pdf) => ({ Pattern: { P1: stream(pdf, 'BT (Rahasia) Tj ET', { Type: 'Pattern', PatternType: 1, PaintType: 1, TilingType: 1, BBox: [0, 0, 50, 50], XStep: 50, YStep: 50, Resources: {} }) } });
  const pattern = '/Pattern cs /P1 scn 50 50 200 200 re f';
  check('pola di area', (await without(await page(pattern, tiled), [[100, 100, 50, 50]])).failed, [0]);
  check('pola di luar area', (await without(await page(pattern, tiled), [[300, 100, 50, 50]])).failed, []);
  const fax = await page('q 200 0 0 150 100 75 cm /Im0 Do Q', (pdf) => {
    const image = pdf.context.obj({ Type: 'XObject', Subtype: 'Image', Width: 40, Height: 30, ColorSpace: 'DeviceGray', BitsPerComponent: 1, Filter: 'CCITTFaxDecode' });
    return { XObject: { Im0: pdf.context.register(PDFRawStream.of(image, new Uint8Array(50))) } };
  });
  check('pindaian faks di area', (await without(fax, [[150, 100, 50, 50]])).failed, [0]);

  const canvas = createCanvas(80, 60);
  canvas.getContext('2d').fillRect(0, 0, 80, 60);
  const picture = canvas.toBuffer('image/jpeg', 90);
  const secret = await page('BT /F1 12 Tf 40 200 Td (Budi Santoso) Tj ET');
  secret.getPage(0).setCropBox(50, 20, 300, 200);
  secret.getPage(0).setRotation(degrees(90));
  const whole = await without(secret, [[10, 10, 20, 20]], { pictures: { 0: new Uint8Array(picture) } });
  const at = await draw(whole.doc, 1);
  check('halamannya digantikan seluruhnya', [whole.text, await has(whole.bytes, 'Budi'), at(3, 3), at(197, 297)], ['', false, [0, 0, 0], [0, 0, 0]]);
}

/* ============================================================== the rest */
console.log('\nLain-lain');
{
  const spelled = [...operations(new TextEncoder().encode('% (komentar\n[(a\\)b\\101) -.5 <4a4>]TJ/N#20a 1 0 0 rg'))];
  check('petunjuk gambar dibaca dengan benar', spelled.map(({ op, args }) => [op, args.length]), [['TJ', 1], ['rg', 4]]);
  check('string, angka, dan nama', [[...spelled[0].args[0][0]], spelled[0].args[0][1], [...spelled[0].args[0][2]], spelled[1].args[0].name], [[97, 41, 98, 65], -0.5, [74, 64], 'N a']);
  check('penutup selalu di bawah tambahan', stacked([{ id: 'a', kind: 'text' }, { id: 'b', kind: 'erase' }, { id: 'c', kind: 'rect' }, { id: 'd', kind: 'erase' }]).map(({ id }) => id), ['b', 'd', 'a', 'c']);
  const pdf = await page('BT /F1 12 Tf 40 200 Td (Utuh) Tj ET');
  pdf.getPage(0).pushOperators(concatTransformationMatrix(1, 0, 0, 1, 0, 0));
  const none = await without(pdf, [[300, 10, 40, 40]]);
  check('area kosong tidak mengubah apa pun', [none.text, none.clean], ['Utuh', true]);
}

console.log(failures === 0 ? '\nSemua pemeriksaan lolos.\n' : `\n${failures} pemeriksaan GAGAL.\n`);
process.exit(failures === 0 ? 0 : 1);
