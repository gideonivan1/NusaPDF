/**
 * Exercises Edit PDF without a browser: the changes and their undoing, how
 * text is laid out, and what the engine writes. The written pages are read
 * and drawn back with pdf.js, the way the user will see them.
 *
 * Run: npm run verify:edit
 */
import { readFileSync } from 'node:fs';
import { createCanvas } from '@napi-rs/canvas';
import fontkit from '@pdf-lib/fontkit';
import { concatTransformationMatrix, degrees, PDFDocument, PDFName, pushGraphicsState, rgb, StandardFonts } from 'pdf-lib';
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import { clearGround } from '../lib/edit/ground.ts';
import { boxOf, fontFile, layoutText, toInk } from '../lib/edit/ink.ts';
import { editReducer, keepOnPage, moveMark, NO_EDITS, resizeMark, straight, textTag } from '../lib/edit/marks.ts';
import { drawn, FIRST_PEN, newText, ordinary } from '../lib/edit/pen.ts';
import { statesLeftOpen } from '../lib/edit/write.ts';
import { edit } from '../lib/pdf/worker.ts';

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

const near = (a, b, slack = 0.6) => Math.abs(a - b) <= slack;

/* ------------------------------------------------- fonts, as in the browser */
const fontData = new Map();
const dataOf = (file) => {
  if (!fontData.has(file)) fontData.set(file, new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url))));
  return fontData.get(file);
};
const measured = new Map();
const metricsOf = (file) => {
  if (!measured.has(file)) {
    const font = fontkit.create(dataOf(file));
    const em = font.unitsPerEm;
    measured.set(file, {
      ascent: font.ascent / em,
      descent: -font.descent / em,
      width: (text) => [...text].reduce((sum, letter) => sum + font.glyphForCodePoint(letter.codePointAt(0)).advanceWidth / em, 0),
    });
  }
  return measured.get(file);
};

const text = (words, x, y, more = {}) => ({ ...newText('t', 0, { x: 0, y: 0 }, FIRST_PEN), text: words, x, y, ...more });
const rect = (x, y, w, h, more = {}) => ({ kind: 'rect', id: 'r', page: 0, x, y, w, h, stroke: null, fill: '#ff0000', width: 2, ...more });

/* ==================================================== changes and undoing */
console.log('\nPerubahan dan urungkan');
{
  const change = (state, to, tag) => editReducer(state, { type: 'change', file: 'a', change: to, tag });
  const ids = (state) => state.marks.map((mark) => mark.id);
  const one = change(NO_EDITS, () => [rect(0, 0, 10, 10)]);
  let dragged = one;
  for (let step = 1; step <= 5; step++) dragged = change(dragged, (marks) => marks.map((mark) => ({ ...mark, x: step * 10 })), 'geser:1');
  check('satu geseran adalah satu langkah', [dragged.marks[0].x, editReducer(dragged, { type: 'undo' }).marks[0].x], [50, 0]);
  const again = change(editReducer(dragged, { type: 'undo' }), (marks) => marks.map((mark) => ({ ...mark, x: 7 })), 'geser:1');
  check('sesudah urungkan, geseran berikutnya langkah baru', editReducer(again, { type: 'undo' }).marks[0].x, 0);
  check('ulangi mengembalikan yang diurungkan', editReducer(editReducer(dragged, { type: 'undo' }), { type: 'redo' }).marks[0].x, 50);

  const empty = change(one, (marks) => [...marks, text('', 5, 5)], textTag('t'));
  const left = editReducer(empty, { type: 'discard', file: 'a', id: 't' });
  check('teks yang ditinggal kosong tidak meninggalkan langkah', [ids(left), left.past.length], [['r'], one.past.length]);
  const written = change(change(one, (marks) => [...marks, text('', 5, 5)], textTag('t')), (marks) => marks.map((mark) => (mark.id === 't' ? { ...mark, text: 'Halo' } : mark)), textTag('t'));
  check('menambah teks dan mengetiknya satu langkah', ids(editReducer(written, { type: 'undo' })), ['r']);
  const wiped = editReducer(change({ ...written, tag: null }, (marks) => marks.map((mark) => (mark.id === 't' ? { ...mark, text: '' } : mark)), textTag('t')), { type: 'discard', file: 'a', id: 't' });
  check('teks lama yang dikosongkan bisa dikembalikan', [ids(wiped), editReducer(wiped, { type: 'undo' }).marks[1].text], [['r'], 'Halo']);
  const other = editReducer(dragged, { type: 'change', file: 'b', change: (marks) => [...marks, rect(1, 1, 1, 1, { id: 'baru' })] });
  check('berkas lain mulai dari kosong', [ids(other), other.past.length], [['baru'], 1]);
}

/* ==================================================== moving and resizing */
console.log('\nGeser dan ubah ukuran');
{
  const box = (mark) => [mark.x, mark.y, mark.w, mark.h];
  const mark = rect(100, 100, 40, 20);
  check('sudut kiri atas ditarik, kanan bawah diam', box(resizeMark(mark, mark, 'nw', -10, -5)), [90, 95, 50, 25]);
  check('tidak bisa dibalik sampai hilang', box(resizeMark(mark, mark, 'se', -500, -500)), [100, 100, 6, 6]);
  check('dengan Shift, sisinya sama', box(resizeMark(mark, mark, 'se', 20, 0, true)), [100, 100, 60, 60]);
  const image = { kind: 'image', id: 'g', page: 0, image: 'x', x: 0, y: 0, w: 80, h: 40 };
  check('gambar tetap sebanding', box(resizeMark(image, image, 'se', 40, 0)), [0, 0, 120, 60]);
  const page = { width: 300, height: 400 };
  const gone = moveMark(mark, 1000, -1000);
  check('selalu tersisa yang bisa dipegang di halaman', box(keepOnPage(gone, gone, page)).slice(0, 2), [288, -8]);
  const ink = { kind: 'ink', id: 'c', page: 0, points: [{ x: 10, y: 10 }, { x: 20, y: 30 }], stroke: '#000000', width: 2 };
  check('coretan ikut melar dengan kotaknya', resizeMark(ink, boxOf(ink, metricsOf), 'se', 10, 20).points, [{ x: 10, y: 10 }, { x: 30, y: 50 }]);
  const flat = { ...ink, points: [{ x: 10, y: 10 }, { x: 50, y: 10 }] };
  checkThat('coretan mendatar tidak menjadi NaN', resizeMark(flat, boxOf(flat, metricsOf), 'se', 5, 5).points.every(({ x, y }) => Number.isFinite(x) && Number.isFinite(y)));
  const end = straight({ x: 0, y: 0 }, { x: 100, y: 8 });
  checkThat('garis dengan Shift menjadi lurus', near(end.y, 0, 1e-6) && end.x > 100);
  check('tarikan ke kiri atas tetap menjadi kotak', box(drawn('rect', 'k', 0, { x: 50, y: 50 }, { x: 20, y: 10 }, FIRST_PEN)), [20, 10, 30, 40]);
  check('klik tanpa menarik menjadi kotak ukuran biasa', box(ordinary('rect', 'k', 0, { x: 100, y: 100 }, FIRST_PEN)), [40, 60, 120, 80]);
}

/* ======================================================== laying out text */
console.log('\nTata letak teks');
{
  const metrics = metricsOf('LiberationSans-Regular.ttf');
  const lines = (mark) => layoutText(mark, metrics).lines.map((line) => line.text);
  check('baris hanya putus di tempat Enter', lines(text('Satu dua tiga\nempat', 0, 0)), ['Satu dua tiga', 'empat']);
  check('dengan lebar, putus di spasi', lines(text('Satu dua tiga empat', 0, 0, { w: 60 })), ['Satu dua', 'tiga empat']);
  const long = lines(text('kependudukanindonesia', 0, 0, { w: 40 }));
  checkThat('kata yang terlalu panjang dipecah, tanpa huruf hilang', long.length > 2 && long.join('') === 'kependudukanindonesia', long.join('|'));
  check('baris kosong dipertahankan', lines(text('a\n\nb', 0, 0, { w: 50 })), ['a', '', 'b']);
  check('spasi di awal baris dipertahankan', lines(text('  a b', 0, 0, { w: 50 })), ['  a b']);
  const ends = ['left', 'center', 'right'].map((align) => {
    const { lines: [line] } = layoutText(text('Halo', 100, 0, { w: 200, align }), metrics);
    return Math.round((line.x - 100) / (200 - metrics.width('Halo') * 12) * 100) / 100;
  });
  check('rata kiri, tengah, kanan', ends, [0, 0.5, 1]);
  check('huruf tebal miring memakai berkasnya sendiri', fontFile(text('', 0, 0, { font: 'serif', bold: true, italic: true })), 'LiberationSerif-BoldItalic.ttf');
}

/* ============================================================ the engine */
console.log('\nMenulis ke PDF');

const geometryOf = async (page) => {
  const { width, height } = page.getViewport({ scale: 1 });
  return { view: [...page.view], rotate: page.rotate, userUnit: page.userUnit, width, height };
};
const open = (bytes) => pdfjs.getDocument({ data: new Uint8Array(bytes).slice(), verbosity: 0, standardFontDataUrl: new URL('../node_modules/pdfjs-dist/standard_fonts/', import.meta.url).href.replace('file:///', '') }).promise;

/** Adds marks as the tool does, and opens what comes out. */
async function edited(pdf, marks, images = {}) {
  const bytes = pdf instanceof PDFDocument ? await pdf.save() : pdf;
  const before = await open(bytes);
  const pages = [];
  for (const index of [...new Set(marks.map((mark) => mark.page))]) {
    pages.push({ index, geometry: await geometryOf(await before.getPage(index + 1)), ink: marks.filter((mark) => mark.page === index).flatMap((mark) => toInk(mark, metricsOf)) });
  }
  const fonts = Object.fromEntries(marks.filter((mark) => mark.kind === 'text').map((mark) => [fontFile(mark), dataOf(fontFile(mark))]));
  const out = await edit(new Uint8Array(bytes).slice().buffer, pages, { fonts, images });
  return { bytes: out, doc: await open(out) };
}

/** Texts with their place from the top left of the page as shown. */
async function textsOn(doc, number = 1) {
  const page = await doc.getPage(number);
  const viewport = page.getViewport({ scale: 1 });
  return (await page.getTextContent()).items
    .filter((item) => item.str.trim())
    .map((item) => {
      const [a, b, , , e, f] = pdfjs.Util.transform(viewport.transform, item.transform);
      return { text: item.str, x: e, y: f, angle: Math.round((Math.atan2(b, a) * 180) / Math.PI) + 0, size: Math.hypot(a, b) };
    });
}

/** Draws a page and gives the colour at a point of it. */
async function drawnPage(doc, number = 1, scale = 2) {
  const page = await doc.getPage(number);
  const viewport = page.getViewport({ scale });
  const canvas = createCanvas(Math.ceil(viewport.width), Math.ceil(viewport.height));
  const context = canvas.getContext('2d');
  context.fillStyle = '#ffffff';
  context.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvas, canvasContext: context, viewport }).promise;
  return (x, y) => [...context.getImageData(Math.floor(x * scale), Math.floor(y * scale), 1, 1).data].slice(0, 3);
}
const alike = (a, b, slack = 12) => a.every((value, index) => Math.abs(value - b[index]) <= slack);
const [RED, WHITE] = [[255, 0, 0], [255, 255, 255]];

/** One red box at 30,40 and a word: where are they on the page as shown? */
async function placedOn(pdf) {
  const { doc } = await edited(pdf, [rect(30, 40, 50, 20), text('Halo dunia', 30, 80)]);
  const colour = await drawnPage(doc);
  const corners = [[31, 41], [79, 59], [28, 50], [82, 50], [50, 37], [50, 63]].map(([x, y]) => colour(x, y));
  const word = (await textsOn(doc)).find((item) => item.text === 'Halo dunia');
  const expected = layoutText(text('Halo dunia', 30, 80), metricsOf('LiberationSans-Regular.ttf')).lines[0];
  const box = corners.every((found, index) => alike(found, index < 2 ? RED : WHITE));
  return { ok: box && word && near(word.x, expected.x) && near(word.y, expected.y) && word.angle === 0 && near(word.size, 12, 0.05), detail: JSON.stringify({ corners, word, expected }) };
}

for (const angle of [0, 90, 180, 270, -90, 450]) {
  const pdf = await PDFDocument.create();
  pdf.addPage([300, 400]).setRotation(degrees(angle));
  const { ok, detail } = await placedOn(pdf);
  checkThat(`tepat di tempatnya di halaman yang diputar ${angle}°`, ok, detail);
}
for (const angle of [0, 90, 180, 270]) {
  const pdf = await PDFDocument.create();
  const page = pdf.addPage([500, 600]);
  page.setMediaBox(-20, 10, 500, 600);
  page.setCropBox(60, 90, 300, 250);
  page.setRotation(degrees(angle));
  const { ok, detail } = await placedOn(pdf);
  checkThat(`tepat di halaman yang dipotong dan diputar ${angle}°`, ok, detail);
}
{
  const pdf = await PDFDocument.create();
  pdf.addPage([300, 400]).setCropBox(-50, -50, 900, 900);
  const beyond = await placedOn(pdf);
  checkThat('tepat bila bagian yang tampil melebihi halamannya', beyond.ok, beyond.detail);

  const unit = await PDFDocument.create();
  unit.addPage([150, 200]).node.set(PDFName.of('UserUnit'), unit.context.obj(2));
  const large = await placedOn(unit);
  checkThat('tepat di halaman bersatuan sendiri (UserUnit)', large.ok, large.detail);

  // What some scanners write: a scale set and never taken back.
  const open1 = await PDFDocument.create();
  const page = open1.addPage([300, 400]);
  page.pushOperators(pushGraphicsState(), concatTransformationMatrix(0.24, 0, 0, 0.24, 20, 30), pushGraphicsState());
  const bent = await placedOn(open1);
  checkThat('tepat walau halamannya meninggalkan skala terbuka', bent.ok, bent.detail);

  const count = async (content) => {
    const made = await PDFDocument.create();
    const sheet = made.addPage([100, 100]);
    sheet.node.set(PDFName.of('Contents'), made.context.register(made.context.flateStream(content)));
    return statesLeftOpen(sheet);
  };
  check(
    'keadaan terbuka dihitung tanpa terkecoh teks, nama, dan gambar',
    [await count('q Q q'), await count('q (q \\) q) Tj /q gs % q q\nQ'), await count('Q Q q'), await count('q BI /W 1 ID q q q EI Q'), await count('q\nq\nQ'), await count('<71> Tj [(q)] TJ q')],
    [1, 0, 1, 0, 1, 1],
  );
}
{
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  for (let index = 1; index <= 3; index++) pdf.addPage([300, 400]).drawText(`Halaman asli ${index}`, { x: 20, y: 370, size: 14, font });
  const content = pdf.context.obj([pdf.context.register(pdf.context.flateStream('0 0 1 rg 10 10 20 20 re f'))]);
  const shared = pdf.context.register(content);
  for (let index = 0; index < 2; index++) pdf.addPage([300, 400]).node.set(PDFName.of('Contents'), shared);

  const { doc } = await edited(pdf, [text('Baris satu\nBaris dua — “é” ½', 50, 100, { page: 1, font: 'serif', italic: true, size: 20 }), text('Harga Rp10.000', 50, 200, { page: 1, font: 'carlito', bold: true, color: '#c62828' }), rect(50, 300, 40, 40, { page: 3 })]);
  check('jumlah halaman tetap', doc.numPages, 5);
  check('halaman lain tidak berubah', (await textsOn(doc, 1)).map((item) => item.text), ['Halaman asli 1']);
  check('teks bisa dicari dan disalin, di atas isi aslinya', (await textsOn(doc, 2)).map((item) => item.text), ['Halaman asli 2', 'Baris satu', 'Baris dua — “é” ½', 'Harga Rp10.000']);
  const rows = (await textsOn(doc, 2)).filter((item) => item.text.startsWith('Baris'));
  checkThat('jarak antarbaris 1,2 kali ukuran huruf', near(rows[1].y - rows[0].y, 24, 0.05), String(rows[1].y - rows[0].y));
  const [fourth, fifth] = [await drawnPage(doc, 4), await drawnPage(doc, 5)];
  checkThat('dua halaman yang berbagi isi tidak saling ketularan', alike(fourth(70, 320), RED) && alike(fifth(70, 320), WHITE) && alike(fifth(20, 380), [0, 0, 255]), JSON.stringify([fourth(70, 320), fifth(70, 320), fifth(20, 380)]));
}
{
  // The same widths on screen and in the PDF, for every font on offer.
  const wrong = [];
  const words = 'AVATAR fi ffl To. Rp1.250.000,00 Ubahlah';
  for (const font of ['sans', 'serif', 'mono', 'carlito']) {
    for (const [bold, italic] of [[false, false], [true, false], [false, true], [true, true]]) {
      const pdf = await PDFDocument.create();
      pdf.addPage([600, 200]);
      const mark = text(words, 20, 50, { font, bold, italic, size: 18 });
      const { doc } = await edited(pdf, [mark]);
      const page = await doc.getPage(1);
      const items = (await page.getTextContent()).items.filter((item) => item.str);
      const width = items.reduce((end, item) => Math.max(end, item.transform[4] + item.width), 0) - 20;
      const expected = layoutText(mark, metricsOf(fontFile(mark))).w;
      if (items.map((item) => item.str).join('') !== words || !near(width, expected, 0.2)) wrong.push(`${fontFile(mark)}: ${width} / ${expected} "${items.map((item) => item.str).join('')}"`);
    }
  }
  checkThat('lebar teks di keenam belas huruf sama dengan di layar', wrong.length === 0, wrong.join('; '));

  const pdf = await PDFDocument.create();
  pdf.addPage([300, 200]);
  const { doc } = await edited(pdf, [text('Lulus 😀 日本 ya', 20, 50)]);
  check('huruf yang tidak dimiliki dilewati tanpa kotak kosong', (await textsOn(doc)).map((item) => item.text.replace(/\s+/g, ' ')).join(' '), 'Lulus ya');
}
{
  const swatch = createCanvas(40, 20);
  const context = swatch.getContext('2d');
  context.fillStyle = '#0000ff';
  context.fillRect(0, 0, 20, 20);
  const png = await swatch.encode('png');
  context.fillStyle = '#00ff00';
  context.fillRect(20, 0, 20, 20);
  const jpg = await swatch.encode('jpeg', 95);

  const pdf = await PDFDocument.create();
  pdf.addPage([300, 400]).drawRectangle({ x: 0, y: 300, width: 300, height: 100, color: rgb(0.5, 0.5, 0.5) });
  const image = (id, x, y, w, h) => ({ kind: 'image', id, page: 0, image: id, x, y, w, h });
  const { doc, bytes } = await edited(
    pdf,
    [
      image('png', 20, 20, 100, 50),
      image('jpg', 150, 20, 100, 50),
      { kind: 'highlight', id: 's', page: 0, x: 20, y: 80, w: 100, h: 40, color: '#ffff00' },
      { kind: 'ellipse', id: 'e', page: 0, x: 150, y: 150, w: 100, h: 60, stroke: '#000000', fill: null, width: 4 },
      { kind: 'arrow', id: 'p', page: 0, from: { x: 20, y: 200 }, to: { x: 120, y: 200 }, stroke: '#ff0000', width: 4 },
      { kind: 'ink', id: 'c', page: 0, points: [{ x: 20, y: 250 }, { x: 60, y: 250 }, { x: 100, y: 250 }], stroke: '#ff0000', width: 6 },
      { kind: 'ink', id: 'd', page: 0, points: [{ x: 200, y: 300 }], stroke: '#ff0000', width: 10 },
    ],
    { png: { data: new Uint8Array(png), type: 'png' }, jpg: { data: new Uint8Array(jpg), type: 'jpg' } },
  );
  const colour = await drawnPage(doc);
  const GREY = [128, 128, 128];
  checkThat('gambar PNG di tempatnya, tembus di bagian kosongnya', alike(colour(45, 45), [0, 0, 255]) && alike(colour(95, 45), GREY), JSON.stringify([colour(45, 45), colour(95, 45)]));
  checkThat('gambar JPEG di tempatnya', alike(colour(175, 45), [0, 0, 255], 40) && alike(colour(225, 45), [0, 255, 0], 40), JSON.stringify([colour(175, 45), colour(225, 45)]));
  checkThat('stabilo tidak menutupi yang di bawahnya', alike(colour(50, 90), [128, 128, 0]) && alike(colour(50, 110), [255, 255, 0]), JSON.stringify([colour(50, 90), colour(50, 110)]));
  checkThat('lingkaran hanya garisnya', alike(colour(200, 150), [0, 0, 0]) && alike(colour(150, 180), [0, 0, 0]) && alike(colour(200, 180), WHITE) && alike(colour(153, 153), WHITE));
  checkThat('panah: batang dan kepalanya', alike(colour(40, 200), RED) && alike(colour(40, 204), WHITE) && alike(colour(105, 205), RED) && alike(colour(119, 204), WHITE), JSON.stringify([colour(40, 200), colour(40, 204), colour(105, 205), colour(119, 204)]));
  checkThat('coretan berujung bulat, dan satu titik adalah titik', alike(colour(18, 250), RED) && alike(colour(60, 252), RED) && alike(colour(200, 304), RED) && alike(colour(204, 304), WHITE), JSON.stringify([colour(18, 250), colour(60, 252), colour(200, 304), colour(204, 304)]));

  const many = await PDFDocument.create();
  for (let index = 0; index < 10; index++) many.addPage([300, 400]);
  const noise = createCanvas(120, 120);
  const pixels = noise.getContext('2d').createImageData(120, 120);
  for (let i = 0, seed = 7; i < pixels.data.length; i++) pixels.data[i] = i % 4 === 3 ? 255 : (seed = (seed * 48271) % 2147483647) & 255;
  noise.getContext('2d').putImageData(pixels, 0, 0);
  const paraf = { paraf: { data: new Uint8Array(await noise.encode('png')), type: 'png' } };
  const once = await edited(many, [image('paraf', 10, 10, 50, 50)], paraf);
  const all = await edited(many, Array.from({ length: 10 }, (_, page) => ({ ...image('paraf', 10, 10, 50, 50), page })), paraf);
  checkThat('gambar yang disalin ke semua halaman disimpan sekali', once.bytes.length > 30000 && all.bytes.length < once.bytes.length * 1.5, `${once.bytes.length} -> ${all.bytes.length}`);
  checkThat('hasilnya bisa diedit lagi', (await edited(bytes, [text('lagi', 20, 350)])).doc.numPages === 1);
}

/* ======================================================= clearing a ground */
console.log('\nLatar tanda tangan');
{
  // Grey paper, darker to one side, with black, blue and red ink.
  const shades = [[205, 203, 198], [190, 188, 184], [200, 199, 195], [198, 196, 190], [205, 203, 198], [201, 200, 196], [30, 30, 32], [40, 60, 150], [200, 60, 60]];
  const pixels = new Uint8ClampedArray(shades.flatMap((shade) => [...shade, 255]));
  clearGround(pixels);
  const alpha = shades.map((_, index) => pixels[index * 4 + 3]);
  checkThat('kertasnya tembus, tinta hitam, biru, dan merah tetap', alpha.slice(0, 6).every((value) => value < 20) && alpha.slice(6).every((value) => value > 235), alpha.join(' '));
  const blank = new Uint8ClampedArray(16);
  clearGround(blank);
  check('gambar yang seluruhnya tembus tidak berubah', [...blank], new Array(16).fill(0));
}

console.log(failures === 0 ? '\nSemua pemeriksaan lolos.\n' : `\n${failures} pemeriksaan GAGAL.\n`);
process.exit(failures === 0 ? 0 : 1);
