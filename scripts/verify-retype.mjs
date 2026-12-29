/**
 * Exercises the changing of text a PDF already has: how lines are read, how the
 * new words are set, and whether the file holds those, not the old ones, and
 * everything else where it was.
 *
 * Run: npm run verify:retype
 */
import { readFileSync } from 'node:fs';
import fontkit from '@pdf-lib/fontkit';
import { createCanvas } from '@napi-rs/canvas';
import { decodePDFRawStream, degrees, PDFDocument, PDFName, PDFRawStream, PDFString, StandardFonts } from 'pdf-lib';
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import { fontOf, lettersOf } from '../lib/edit/letters.ts';
import { editReducer, isVisible, NO_EDITS, stacked, textTag } from '../lib/edit/marks.ts';
import { isRetyped } from '../lib/edit/retype/check.ts';
import { compose } from '../lib/edit/retype/compose.ts';
import { alike, learn } from '../lib/edit/retype/fonts.ts';
import { linesOf, spokenParts, textOf } from '../lib/edit/retype/lines.ts';
import { retypedPage } from '../lib/edit/retype/pieces.ts';
import { findLetters, retype } from '../lib/pdf/worker.ts';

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

const N = (text) => PDFName.of(text);
const root = new URL('../', import.meta.url).pathname.replace(/^\/(?=\w:)/, '');
const open = (bytes) => pdfjs.getDocument({ data: bytes.slice(), verbosity: 0, standardFontDataUrl: `${root}node_modules/pdfjs-dist/standard_fonts/` }).promise;

const files = {};
const measured = new Map();
const metricsOf = (file) => {
  if (!measured.has(file)) {
    files[file] = new Uint8Array(readFileSync(`${root}public/fonts/${file}`));
    const font = fontkit.create(files[file]);
    measured.set(file, { ascent: 0.9, descent: 0.2, width: (text) => [...text].reduce((sum, letter) => sum + font.glyphForCodePoint(letter.codePointAt(0)).advanceWidth / font.unitsPerEm, 0) });
  }
  return measured.get(file);
};

/** What the browser reads of a document before a line can be changed. */
async function read(pdf) {
  const bytes = pdf instanceof Uint8Array ? pdf : await pdf.save();
  const doc = await open(bytes);
  const fonts = {};
  const pages = [];
  for (let index = 0; index < doc.numPages; index++) {
    const page = await doc.getPage(index + 1);
    const { width, height } = page.getViewport({ scale: 1 });
    const geometry = { view: [...page.view], rotate: page.rotate, userUnit: page.userUnit, width, height };
    const letters = await lettersOf(page, pdfjs.OPS);
    const infos = new Map();
    for (const id of new Set(letters.map((letter) => letter.fontId))) infos.set(id, await fontOf(page, id));
    learn(fonts, letters, (id) => infos.get(id));
    pages.push({ index, geometry, letters, lines: linesOf(letters, geometry, fonts) });
  }
  return { bytes, doc, pages, fonts };
}

const mark = (line, text, more = {}) => ({ kind: 'retype', id: line.id, page: 0, x: 0, y: 0, line, text, hold: line.hold, ...more });

/** Changes lines, given as what they start with and what they are to say, and looks at the result. */
async function changed(pdf, changes, { index = 0, move = {} } = {}) {
  const { bytes, pages } = await read(pdf);
  const { geometry, letters, lines } = pages[index];
  const marks = Object.entries(changes).map(([start, text]) => {
    const line = lines.find((one) => textOf(one).startsWith(start));
    if (!line) throw new Error(`tidak ada baris "${start}", yang ada: ${lines.map(textOf).join(' | ')}`);
    return mark(line, text, move);
  });
  const { page, expected } = retypedPage(index, marks, geometry, metricsOf);
  const made = await retype(bytes.slice().buffer, [page], files);
  const doc = await open(made);
  const after = await lettersOf(await doc.getPage(index + 1), pdfjs.OPS);
  const again = await read(made);
  return { bytes: made, source: bytes, doc, before: letters, after, page, expected, good: isRetyped(letters, after, page.take, expected), lines: again.pages[index].lines.map(textOf), pages: again.pages };
}

async function everything(bytes) {
  const pdf = await PDFDocument.load(bytes, { updateMetadata: false });
  const out = [];
  for (const [, object] of pdf.context.enumerateIndirectObjects()) {
    out.push(object instanceof PDFRawStream ? object.dict.toString() : object.toString());
    if (!(object instanceof PDFRawStream)) continue;
    try {
      out.push(Buffer.from(decodePDFRawStream(object).decode()).toString('latin1'));
    } catch {
      out.push(Buffer.from(object.contents).toString('latin1'));
    }
  }
  return out.join('\n');
}

async function draw(bytes, scale = 2) {
  const page = await (await open(bytes)).getPage(1);
  const viewport = page.getViewport({ scale });
  const canvas = createCanvas(Math.round(viewport.width), Math.round(viewport.height));
  const context = canvas.getContext('2d');
  context.fillStyle = '#ffffff';
  context.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvas, canvasContext: context, viewport }).promise;
  return (x, y, w, h) => Buffer.from(context.getImageData(x * scale, y * scale, w * scale, h * scale).data);
}

/** A page of 400 by 300 with instructions written by hand. */
async function page(contents, fill = () => ({})) {
  const pdf = await PDFDocument.create();
  const sheet = pdf.addPage([400, 300]);
  const [regular, bold] = [await pdf.embedFont(StandardFonts.Helvetica), await pdf.embedFont(StandardFonts.HelveticaBold)];
  await regular.embed();
  await bold.embed();
  const { Font = {}, ...rest } = fill(pdf, sheet, regular);
  sheet.node.set(N('Resources'), pdf.context.obj({ Font: { F1: regular.ref, F2: bold.ref, ...Font }, ...rest }));
  sheet.node.set(N('Contents'), pdf.context.register(pdf.context.flateStream(contents)));
  return pdf;
}
const stream = (pdf, data, dict) => pdf.context.register(pdf.context.flateStream(data, dict));
const linesIn = async (contents, fill) => (await read(await page(contents, fill))).pages[0].lines;
const places = (glyphs) => glyphs.map(({ x }) => Math.round(x * 100) / 100);

/* ============================================================ the lines */
console.log('\nMembaca baris');
{
  const at = (x, y, text, more = '') => `BT /F1 12 Tf ${more} ${x} ${y} Td (${text}) Tj ET `;
  check('potongan yang bersambung menjadi satu baris', (await linesIn('BT /F1 12 Tf 40 200 Td (Nama: ) Tj (Budi ) Tj /F2 12 Tf (Santoso) Tj ET')).map(textOf), ['Nama: Budi Santoso']);
  check('kolom yang berjauhan tidak digabung', (await linesIn(at(40, 200, 'Jumlah') + at(200, 200, '1.250'))).map(textOf), ['Jumlah', '1.250']);
  check('jarak tanpa huruf spasi terbaca sebagai spasi', (await linesIn('BT /F1 12 Tf 40 200 Td [(Nama) -300 (Budi)] TJ ET')).map(textOf), ['Nama Budi']);
  check('jarak kerning bukan spasi', (await linesIn('BT /F1 12 Tf 40 200 Td [(N) 40 (a) -60 (ma)] TJ ET')).map(textOf), ['Nama']);
  check('spasi di ujung baris tidak ikut', (await linesIn('BT /F1 12 Tf 40 200 Td (Nama  ) Tj ET')).map(textOf), ['Nama']);
  check('pangkat dan baris di sebelahnya berdiri sendiri', (await linesIn('BT /F1 12 Tf 40 200 Td (luas m) Tj /F1 7 Tf 5 Ts (2) Tj /F1 12 Tf 0 Ts ( tanah) Tj ET')).map(textOf).sort(), ['2', 'luas m', 'tanah']);
  check('huruf yang digambar dua kali agar tebal dihitung sekali', (await linesIn(at(40, 200, 'Tebal') + at(40.3, 200, 'Tebal'))).map((line) => [textOf(line), line.letters.length]), [['Tebal', 10]]);
  check('teks tak terlihat dari OCR tidak ditawarkan', (await linesIn(at(40, 200, 'Hasil OCR', '3 Tr'))).length, 0);
  check('teks di luar halaman tidak ditawarkan', (await linesIn(at(500, 200, 'Di luar'))).length, 0);
  check('teks di lapisan yang bisa dimatikan tidak ditawarkan', (await linesIn(`/OC /L BDC ${at(40, 200, 'Lapisan')} EMC ${at(40, 100, 'Biasa')}`, (pdf) => ({ Properties: { L: pdf.context.register(pdf.context.obj({ Type: 'OCG', Name: PDFString.of('L') })) } }))).map(textOf), ['Biasa']);

  const column = await linesIn(at(40, 200, 'Baris pertama') + at(40, 186, 'Baris') + at(300, 200, '1.250') + at(310.01, 186, '250'));
  check('perataan ditebak dari baris di sekitarnya', column.map((line) => [textOf(line), line.hold]), [['Baris pertama', 'left'], ['1.250', 'right'], ['Baris', 'left'], ['250', 'right']]);
  const helvetica = await (await PDFDocument.create()).embedFont(StandardFonts.Helvetica);
  const title = helvetica.widthOfTextAtSize('Surat Tugas', 12);
  check('judul di tengah halaman tetap di tengah', (await linesIn(at(200 - title / 2, 260, 'Surat Tugas') + at(40, 200, 'Isi surat'))).map((line) => line.hold), ['center', 'left']);

  const [dotted] = await linesIn(at(40, 200, 'Nama ............ umur ____ tahun'));
  check('titik-titik isian tetap bisa ditulisi', spokenParts(dotted).length, 3);
  const [turned] = await linesIn('BT /F1 12 Tf 0 1 -1 0 100 80 Tm (Tegak) Tj ET');
  check('baris tegak dikenali arahnya', turned.along.map(Math.round), [0, -1]);
}

/* ======================================================== the new words */
console.log('\nMenyusun kata baru');
{
  const [line] = await linesIn('BT /F1 12 Tf 40 200 Td (Kepada ) Tj /F2 12 Tf (Budi Santoso) Tj /F1 12 Tf ( di Jakarta) Tj ET');
  const text = textOf(line);
  const same = compose(line, text, 'left', metricsOf);
  check('tanpa perubahan, setiap huruf di tempatnya', places(same.glyphs), places(line.units));
  const two = compose(line, 'Kepada Budi Santoso di Jakarta'.replace('Kepada', 'Kpd').replace('Jakarta', 'Jakatra'), 'left', metricsOf);
  const styleOf = (made, word) => {
    const from = made.glyphs.map((glyph) => glyph.text).join('').indexOf(word);
    return new Set(made.glyphs.slice(from, from + word.length).map((glyph) => line.styles[glyph.style].font)).size === 1 ? line.styles[made.glyphs[from].style].font : 'campur';
  };
  checkThat('kata di antara dua perubahan tetap tebal', styleOf(two, 'Budi Santoso') === styleOf(same, 'Budi Santoso') && styleOf(two, 'Budi Santoso') !== styleOf(two, 'Kpd'));
  checkThat('kata pengganti memakai gaya kata yang diganti', styleOf(compose(line, text.replace('Santoso', 'Satino'), 'left', metricsOf), 'Satino') === styleOf(same, 'Santoso'));
  const right = compose(line, `${text} saja`, 'right', metricsOf);
  checkThat('rata kanan: tepi kanan tetap', right.from < 0 && Math.abs(right.glyphs.at(-1).x + right.glyphs.at(-1).width - line.width) < 0.01);
  const middle = compose(line, `${text} saja`, 'center', metricsOf);
  checkThat('rata tengah: titik tengah tetap', Math.abs(middle.glyphs[0].x + middle.glyphs.at(-1).x + middle.glyphs.at(-1).width - line.width) < 0.01);
  const both = compose(line, text.replace('di ', 'ke '), 'both', metricsOf);
  checkThat('rata kanan-kiri: spasi menyesuaikan', Math.abs(both.glyphs.at(-1).x + both.glyphs.at(-1).width - line.width) < 0.01);
  check('huruf yang tidak dikenal dilaporkan', compose(line, `${text} XΩ`, 'left', metricsOf).lacking.map(({ letters }) => letters), [['X', 'Ω']]);
  checkThat('hanya gaya yang kekurangan huruf yang diganti', new Set(compose(line, `${text} X`, 'left', metricsOf).glyphs.map((glyph) => glyph.file)).size === 2);
  check('baris yang dikosongkan', compose(line, '', 'left', metricsOf).glyphs, []);

  check('huruf yang mirip', [{ name: 'ABCDEF+TimesNewRomanPS-BoldMT', bold: true }, { name: 'ArialNarrow' }, { name: 'Calibri-Italic', italic: true }, { name: 'Cambria' }, { name: 'CourierNewPSMT' }, { name: 'Tanpa', fallbackName: 'serif' }].map(alike), [
    'LiberationSerif-Bold.ttf', 'LiberationSansNarrow-Regular.ttf', 'Carlito-Italic.ttf', 'Caladea-Regular.ttf', 'LiberationMono-Regular.ttf', 'LiberationSerif-Regular.ttf',
  ]);

  const one = mark(line, text);
  check('baris yang tidak diubah bukan perubahan', [isVisible(one), isVisible({ ...one, text: '' }), isVisible({ ...one, x: 3 })], [false, true, true]);
  const edits = editReducer(NO_EDITS, { type: 'change', file: 'a', tag: textTag(one.id), change: (all) => [...all, one] });
  check('batal mengubah tidak meninggalkan langkah urungkan', editReducer(edits, { type: 'discard', file: 'a', id: one.id }).past, []);
  check('baris yang diubah ada di bawah yang dihapus dan ditambahkan', stacked([{ kind: 'text' }, { kind: 'erase' }, { kind: 'retype' }]).map(({ kind }) => kind), ['retype', 'erase', 'text']);
}

/* ============================================================ the file */
console.log('\nBerkas hasil');
{
  const pdf = await page('0 0 0 0.8 k BT /F1 12 Tf 40 200 Td (Nama: Budi Santoso) Tj 0 -20 Td (Alamat: Solo) Tj ET 1 0 0 rg 40 100 50 20 re f');
  const made = await changed(pdf, { Nama: 'Nama: Sandi Santoso' });
  checkThat('kata baru ada, dan semua yang lain di tempatnya', made.good, made.lines.join('|'));
  check('barisnya terbaca utuh', made.lines.sort(), ['Alamat: Solo', 'Nama: Sandi Santoso']);
  const all = await everything(made.bytes);
  checkThat('kata lama tidak tertinggal di berkas', !all.includes('Budi') && !all.includes(Buffer.from('Budi').toString('hex')));
  checkThat('warna CMYK tetap CMYK', /q 0 0 0 0\.8 k BT/.test(all));
  checkThat('memakai huruf dokumen sendiri', !all.includes('Liberation'));
  const [old, now] = [await draw(made.source), await draw(made.bytes)];
  checkThat('gambar di luar baris itu sama persis', old(0, 110, 400, 190).equals(now(0, 110, 400, 190)) && !old(0, 80, 400, 30).equals(now(0, 80, 400, 30)));

  const other = await changed(pdf, { Nama: 'Nama: Xaverius Žižek' });
  checkThat('huruf yang tidak ada di dokumen memakai huruf yang mirip', other.good && other.lines.includes('Nama: Xaverius Žižek') && (await everything(other.bytes)).includes('Liberation'), other.lines.join('|'));
  const gone = await changed(pdf, { Nama: '' });
  checkThat('baris yang dikosongkan hilang', gone.good && gone.lines.join() === 'Alamat: Solo');
  const moved = await changed(pdf, { Nama: 'Nama: Budi Santoso' }, { move: { x: 30, y: 15 } });
  const first = moved.after[moved.before.length - moved.page.take.length];
  checkThat('baris yang digeser pindah sejauh itu', moved.good && Math.abs(first.placed[4] - 70) < 0.01 && Math.abs(first.placed[5] - 185) < 0.01);

  checkThat('pemeriksa menolak bila ada huruf lain yang bergeser', !isRetyped(made.before, made.after.map((letter, index) => (index === 0 ? { ...letter, placed: letter.placed.map((value) => value + 2) } : letter)), made.page.take, made.expected));
  checkThat('pemeriksa menolak bila kata baru tidak lengkap', !isRetyped(made.before, made.after.slice(0, -1), made.page.take, made.expected));
  let error = '';
  await retype(made.source.slice().buffer, [{ index: 0, take: [{ x: 1, y: 1, code: 65 }], pieces: [] }], {}).catch((reason) => (error = reason.message));
  checkThat('huruf yang tidak ditemukan menjadi kesalahan yang jelas', error.startsWith('E_RETYPE:'), error);
}
{
  const good = async (label, contents, changes, fill, more) => {
    const made = await changed(await page(contents, fill), changes, more);
    checkThat(label, made.good && Object.values(changes).every((text) => made.lines.includes(text)), made.lines.join('|'));
    return made;
  };
  await good("operator ' dan \"", "BT /F1 12 Tf 14 TL 40 200 Td (Satu) Tj (Dua tiga) ' 1 0.5 (Empat lima) \" (Enam) ' ET", { Dua: 'Dua dua', Empat: 'Empat enam' });
  await good('jarak huruf, lebar huruf, dan huruf terangkat', 'BT /F1 12 Tf 1.5 Tc 80 Tz 3 Ts 40 200 Td (Rapat renggang) Tj 0 Tc 100 Tz 0 Ts 0 -20 Td (Biasa) Tj ET', { Rapat: 'Rapat ganggang' });
  await good('skala yang dibiarkan terbuka', 'q 0.5 0 0 0.5 0 0 cm BT /F1 24 Tf 80 400 Td (Skala terbuka) Tj ET', { Skala: 'Skala buka' });
  await good('Q berlebih di isi halaman', 'Q 2 0 0 2 0 0 cm Q BT /F1 6 Tf 20 100 Td (Ganjil sekali) Tj ET', { Ganjil: 'Ganjil sekali kali' });
  const seen = await good('teks transparan', '/G gs BT /F1 12 Tf 40 200 Td (Samar sekali) Tj ET', { Samar: 'Samar sama' }, () => ({ ExtGState: { G: { ca: 0.4 } } }));
  check('tetap setransparan semula', Math.round(seen.after.at(-1).alpha * 100), 40);
  const outlined = await good('huruf bergaris tepi', '1 0 0 RG 0.4 w 2 Tr BT /F1 12 Tf 40 200 Td (Tebal garis) Tj ET', { Tebal: 'Tebal tegas' });
  check('garis tepinya terbawa', [outlined.after.at(-1).mode, outlined.after.at(-1).stroke, Math.round(outlined.after.at(-1).strokeWidth * 10)], [2, '#ff0000', 4]);

  const form = await page('q 1 0 0 1 20 30 cm /X Do Q q 1 0 0 1 20 130 cm /X Do Q', (pdf, _, font) => ({ XObject: { X: stream(pdf, 'BT /H 12 Tf 10 20 Td (Cap kantor) Tj ET', { Type: 'XObject', Subtype: 'Form', BBox: [0, 0, 200, 80], Resources: { Font: { H: font.ref } } }) } }));
  const inForm = await changed(form, { Cap: 'Cap kotor' });
  checkThat('teks di dalam form, hanya di satu tempatnya', inForm.good && inForm.lines.sort().join() === 'Cap kantor,Cap kotor', inForm.lines.join('|'));

  const tagged = await page('/Span <</MCID 0 /ActualText (Budi rahasia)>> BDC BT /F1 12 Tf 40 200 Td (Budi rahasia) Tj ET EMC');
  const clean = await changed(tagged, { Budi: 'Budi bahasa' });
  checkThat('teks pengganti untuk pembaca layar ikut bersih', clean.good && !(await everything(clean.bytes)).includes('rahasia'));

  for (const rotate of [90, 180, 270]) {
    const turned = await page('BT /F1 12 Tf 40 200 Td (Halaman putar) Tj ET');
    turned.getPage(0).setRotation(degrees(rotate));
    turned.getPage(0).setCropBox(10, 20, 380, 270);
    const made = await changed(turned, { Halaman: 'Halaman rata' });
    checkThat(`halaman diputar ${rotate} derajat dan dipotong`, made.good && made.lines.join() === 'Halaman rata');
  }
}
{
  const pdf = await PDFDocument.create();
  pdf.registerFontkit(fontkit);
  const font = await pdf.embedFont(readFileSync(`${root}public/fonts/LiberationSerif-Regular.ttf`), { subset: true });
  pdf.addPage([400, 300]).drawText('Nomor surat 12', { x: 40, y: 200, size: 12, font });
  pdf.addPage([400, 300]).drawText('Tahun 2026', { x: 40, y: 200, size: 12, font });
  const made = await changed(pdf, { Nomor: 'Nomor surat 2026' });
  checkThat('huruf dari halaman lain dipakai, dalam huruf dokumen sendiri', made.good && made.lines.join() === 'Nomor surat 2026' && made.expected.length > 0 && made.page.pieces.every((piece) => piece.file === null));
  check('halaman lain tetap', made.pages[1].lines.map(textOf), ['Tahun 2026']);

  const found = async (source, key) => {
    const { bytes, pages: [first] } = await read(source);
    return findLetters(key, bytes.slice().buffer, 0, first.letters.map(({ placed, code }) => ({ x: placed[4], y: placed[5], code })));
  };
  checkThat('semua huruf bisa ditemukan sebelum mulai mengetik', (await found(pdf, 'a')).every(Boolean));
  check('dokumen yang belum dikirim diminta dulu', await findLetters('b', null, 0, []), null);
  const guessed = await page('BT /F9 12 Tf 40 200 Td (Lebar tak pasti) Tj ET', (one) => ({ Font: { F9: one.context.register(one.context.obj({ Type: 'Font', Subtype: 'TrueType', BaseFont: 'Aneh' })) } }));
  checkThat('huruf yang lebarnya tidak pasti tidak ditawarkan', !(await found(guessed, 'c')).some(Boolean));
}

console.log(failures === 0 ? '\nSemua pemeriksaan lolos.' : `\n${failures} pemeriksaan GAGAL.`);
process.exit(failures === 0 ? 0 : 1);
