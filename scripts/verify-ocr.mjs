/**
 * Verifies OCR end to end: scans are drawn with the bundled fonts, so every
 * word and its place on the page are known, then read and turned into a
 * searchable PDF, a Word document, or a worksheet, by the same code the site runs.
 *
 * Also guards the reason two models are needed: `ind` alone turns "87,5%" into
 * "87,526".
 *
 * Run: npm run verify:ocr
 */
import { fileURLToPath } from 'node:url';
import { createCanvas, GlobalFonts } from '@napi-rs/canvas';
import * as docx from 'docx';
import { strFromU8, unzipSync } from 'fflate';
import { degrees, PDFDocument, StandardFonts } from 'pdf-lib';
import { detectSkew, detectTables, toGray } from '../lib/ocr/grid.ts';
import { mergeReadings } from '../lib/ocr/merge.ts';
import { isPictureOfPage, isScanned, readScannedPage } from '../lib/ocr/read-page.ts';
import { measureScan } from '../lib/ocr/scan-page.ts';
import { buildScanSheet } from '../lib/ocr/scan-sheet.ts';
import { convertPdfToDocx } from '../lib/office/pdf-to-docx/index.ts';
import { addTextLayer } from '../lib/pdf/worker.ts';
import { openNodeEngine } from './ocr-engine.mjs';

const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');

let failures = 0;
function checkThat(label, condition, detail = '') {
  console.log(`${condition ? '  PASS' : '  FAIL'}  ${label}`);
  if (!condition) {
    failures++;
    if (detail) console.log(`        ${detail}`);
  }
}

console.log('\nNusaPDF — verifikasi OCR\n');

/* ===================================================== penggabungan dua model */

console.log('penggabungan dua model');
{
  const word = (text, x0, x1) => ({ text, confidence: 90, box: [x0, 0, x1, 20], baseline: 16, size: 20 });
  const merge = (ind, eng) => mergeReadings([ind], [eng])[0].map((w) => w.text + (w.uncertain ? '?' : ''));
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

  checkThat('persen diambil dari eng', same(merge([word('87,526', 0, 60)], [word('87,5%', 0, 60)]), ['87,5%']));
  checkThat('digit yang berbeda ditandai', same(merge([word('81,526', 0, 60)], [word('87,5%', 0, 60)]), ['87,5%?']));
  checkThat('angka biasa tidak diubah jadi persen', same(merge([word('7096', 0, 60)], [word('7096', 0, 60)]), ['7096']));
  checkThat('selain celah, ind yang dipakai', same(merge([word('199903', 0, 60)], [word('189903', 0, 60)]), ['199903?']));
  checkThat(
    'satu kata ind untuk beberapa kata eng tidak hilang atau berulang',
    same(
      merge([word('4596«10096', 0, 100)], [word('45%', 0, 30), word('=', 40, 50), word('100%', 60, 100)])
        .map((text) => text.replace('?', '')),
      ['45%', '=', '100%'],
    ),
  );
}

/* ======================================================= halaman pindai buatan */

GlobalFonts.registerFromPath(fileURLToPath(new URL('../public/fonts/LiberationSans-Regular.ttf', import.meta.url)), 'Uji');

/** An A4 sheet at 200 dpi, which is what office scanners produce. */
const DPI = 200;
const [W, H] = [1654, 2339];
const sheet = (paint, tilt = 0) => {
  const canvas = createCanvas(W, H);
  const context = canvas.getContext('2d');
  context.fillStyle = '#fff';
  context.fillRect(0, 0, W, H);
  context.fillStyle = '#000';
  context.translate(W / 2, H / 2);
  context.rotate((tilt * Math.PI) / 180);
  context.translate(-W / 2, -H / 2);
  context.font = '34px Uji';
  paint(context);
  return canvas;
};
const grayOf = (canvas) =>
  toGray(canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data, canvas.width, canvas.height);

const TEXT = [
  'Realisasi keuangan mencapai 87,5% dari pagu anggaran',
  'Progres fisik 100% dan progres keuangan 95,42%',
  'Kenaikan sebesar 3% (tiga persen) per tahun',
  'Nilai 96 dan 7096 bukan persentase',
  'Peraturan Menteri Nomor 12 Tahun 2025',
];
const textAt = (i) => [180, 300 + i * 110];
const writeText = (context) => TEXT.forEach((line, i) => context.fillText(line, ...textAt(i)));

/** Three columns; the first row spans all of them, and "Bidang" spans two rows. */
const ruled = (context) => {
  for (const y of [300, 400, 700]) context.fillRect(150, y, 1350, 4);
  context.fillRect(600, 550, 900, 4);
  for (const x of [150, 1500]) context.fillRect(x, 300, 4, 404);
  for (const x of [600, 1050]) context.fillRect(x, 400, 4, 304);
};
const table = (context) => {
  ruled(context);
  context.fillText('Lampiran Surat Keputusan', 180, 220);
  context.fillText('Demikian untuk dilaksanakan', 180, 800);
  context.fillText('Rekapitulasi Kegiatan Tahun Anggaran 2025', 400, 362);
  context.fillText('Bidang', 180, 560);
  context.fillText('Target', 640, 490);
  context.fillText('75%', 1090, 490);
  context.fillText('Realisasi', 640, 640);
  context.fillText('62,5%', 1090, 640);
};

console.log('\nkemiringan dan garis tabel');
{
  const skew = detectSkew(grayOf(sheet(ruled, 1.2)));
  checkThat('kemiringan 1,2° terukur', Math.abs(skew - 1.2) <= 0.1, `terukur ${skew.toFixed(2)}°`);

  const { tables } = detectTables(grayOf(sheet(ruled)));
  const cells = tables[0]?.cells.map(({ box }) => box.map((v) => Math.round(v / 50) * 50).join(','));
  checkThat(
    'sel gabungan mendatar dan menurun terbaca sebagai satu sel',
    JSON.stringify(cells) ===
      JSON.stringify(['150,300,1500,400', '150,400,600,700', '600,400,1050,550', '1050,400,1500,550', '600,550,1050,700', '1050,550,1500,700']),
    JSON.stringify(cells),
  );
  checkThat('halaman teks tidak dikira tabel', detectTables(grayOf(sheet(writeText))).tables.length === 0);

  const { tables: two } = detectTables(
    grayOf(
      sheet((context) => {
        ruled(context);
        context.translate(0, 700);
        ruled(context);
      }),
    ),
  );
  checkThat('dua tabel terpisah dikenali sendiri-sendiri', two.length === 2 && two.every(({ cells }) => cells.length === 6));

  const framed = sheet((context) => {
    context.lineWidth = 4;
    context.strokeRect(100, 150, 1450, 1000);
    writeText(context);
  });
  checkThat('bingkai di sekeliling teks bukan tabel', detectTables(grayOf(framed)).tables.length === 0);
}

/* ============================================= PDF pindai -> PDF bisa dicari */

/** Turns a canvas a quarter clockwise or counterclockwise. */
const turned = (canvas, clockwise) => {
  const out = createCanvas(canvas.height, canvas.width);
  const context = out.getContext('2d');
  context.translate(out.width / 2, out.height / 2);
  context.rotate(((clockwise ? 90 : -90) * Math.PI) / 180);
  context.drawImage(canvas, -canvas.width / 2, -canvas.height / 2);
  return out;
};

const doc = await PDFDocument.create();
const helvetica = await doc.embedFont(StandardFonts.Helvetica);
const addScan = async (canvas, [x, y] = [0, 0]) => {
  const [width, height] = [(canvas.width * 72) / DPI, (canvas.height * 72) / DPI];
  const page = doc.addPage([width, height]);
  if (x || y) page.setMediaBox(x, y, width, height);
  page.drawImage(await doc.embedPng(await canvas.encode('png')), { x, y, width, height });
  return page;
};

const PAGES = [
  { name: 'miring 1,5°, kotak halaman bergeser', tilt: 1.5 },
  { name: 'gambar menyamping, ditegakkan oleh /Rotate' },
  { name: 'gambar menyamping, diputar pengguna', rotation: 90 },
];
await addScan(sheet(writeText, 1.5), [40, 60]);
(await addScan(turned(sheet(writeText), false))).setRotation(degrees(90));
await addScan(turned(sheet(writeText), false));
await addScan(sheet(table));
const signed = await addScan(sheet((context) => writeText(context)));
const FOOTER = 'Dokumen ini ditandatangani secara elektronik';
signed.drawText(FOOTER, { x: 60, y: 40, size: 10, font: helvetica });
doc.addPage([595, 842]).drawText('Halaman ini sudah berisi teks digital sejak awal', { x: 60, y: 700, size: 12, font: helvetica });
const source = await doc.save();

const open = (bytes) => pdfjs.getDocument({ data: bytes.slice(), verbosity: 0 }).promise;
const scans = await open(source);
const pageNumbers = Array.from({ length: scans.numPages }, (_, i) => i + 1);

console.log('\nmemilih halaman');
const scanned = [];
for (const number of pageNumbers) scanned.push(await isScanned(await scans.getPage(number), pdfjs.OPS));
checkThat('halaman pindai dikenali, termasuk yang berfooter digital', scanned.slice(0, 5).every(Boolean), String(scanned));
checkThat('halaman digital dilewati', scanned[5] === false);

const engine = await openNodeEngine(2);
const readings = await Promise.all(
  pageNumbers.slice(0, 5).map(async (number) =>
    readScannedPage(await scans.getPage(number), { engine, createCanvas, rotation: PAGES[number - 1]?.rotation }),
  ),
);

/* ---------------------------------------------- surat pindai untuk Word */

for (const [file, name] of [['Regular', 'Surat'], ['Bold', 'Surat Tebal']]) {
  GlobalFonts.registerFromPath(fileURLToPath(new URL(`../public/fonts/LiberationSerif-${file}.ttf`, import.meta.url)), name);
}
const OPENING =
  'Sehubungan dengan pelaksanaan kegiatan Tahun Anggaran 2025, bersama ini kami sampaikan bahwa realisasi keuangan sampai dengan bulan September telah mencapai 72,4% dari pagu yang tersedia.';
const CLOSING =
  'Berdasarkan hasil evaluasi, terdapat keterlambatan pengadaan material di beberapa lokasi pekerjaan. Untuk itu diminta perhatian Saudara agar pekerjaan dapat selesai tepat waktu sesuai kontrak.';

const pt = (points) => (points * DPI) / 72;
/** Justified text 450pt wide, the way a letter is set. */
const paragraph = (context, text, x, y) => {
  context.font = `${pt(12)}px Surat`;
  const width = (line) => context.measureText(line.join('')).width;
  const lines = [[]];
  let room = pt(450 - 36);
  for (const word of text.split(' ')) {
    if (context.measureText([...lines.at(-1), word].join(' ')).width > room) {
      lines.push([]);
      room = pt(450);
    }
    lines.at(-1).push(word);
  }
  lines.forEach((line, i) => {
    let at = pt(x + (i === 0 ? 36 : 0));
    const natural = context.measureText(' ').width;
    const gap = i === lines.length - 1 ? natural : (pt(450 - (i === 0 ? 36 : 0)) - width(line)) / (line.length - 1);
    for (const word of line) {
      context.fillText(word, at, pt(y + i * 18));
      at += context.measureText(word).width + gap;
    }
  });
};
const letter = (x) => (context) => {
  context.font = `${pt(14)}px Surat Tebal`;
  context.textAlign = 'center';
  context.fillText('LAPORAN PELAKSANAAN KEGIATAN', pt(x + 225), pt(112));
  context.textAlign = 'left';
  paragraph(context, OPENING, x, 140);
  paragraph(context, CLOSING, x, 206);

  for (const y of [280, 310, 340]) context.fillRect(pt(x), pt(y), pt(450), 3);
  for (const at of [0, 300, 450]) context.fillRect(pt(x + at), pt(280), 3, pt(60) + 3);
  context.font = `${pt(12)}px Surat`;
  context.fillText('Pembangunan jaringan perpipaan', pt(x + 6), pt(299));
  context.fillText('75,20%', pt(x + 350), pt(299));
  context.fillText('Rehabilitasi gedung sekolah', pt(x + 6), pt(329));
  context.fillText('64,05%', pt(x + 350), pt(329));

  context.strokeStyle = '#2040a0';
  context.lineWidth = 5;
  context.beginPath();
  context.arc(pt(x + 330), pt(480), pt(45), 0, 2 * Math.PI);
  context.stroke();
};

const letters = await PDFDocument.create();
for (const [x, tilt] of [[72, 0.8], [84, -0.5]]) {
  const page = letters.addPage([595.4, 842]);
  page.drawImage(await letters.embedJpg(await sheet(letter(x), tilt).encode('jpeg', 80)), { x: 0, y: 0, width: 595.4, height: 842 });
}
letters.addPage([595.4, 842]).drawText('Halaman digital biasa di akhir berkas', {
  x: 84, y: 740, size: 12, font: await letters.embedFont(StandardFonts.Helvetica),
});
const letterPdf = await open(await letters.save());
const chosen = [];
for (const number of [1, 2, 3]) chosen.push(await isPictureOfPage(await letterPdf.getPage(number), pdfjs.OPS));
const measured = await Promise.all(
  [1, 2].map(async (number) => measureScan(await letterPdf.getPage(number), pdfjs.OPS, { engine, createCanvas })),
);

/* ---------------------------------------------- tabel pindai untuk Excel */

/** Paper grain, light enough to stay paper. */
const grainy = (canvas) => {
  const context = canvas.getContext('2d');
  const image = context.getImageData(0, 0, W, H);
  let seed = 9;
  for (let i = 0; i < image.data.length; i += 4) {
    seed = (seed * 1103515245 + 12345) & 0x7fffffff;
    for (let k = 0; k < 3; k++) image.data[i + k] = Math.max(0, image.data[i + k] - ((seed >> 16) % 28));
  }
  context.putImageData(image, 0, 0);
  return canvas;
};
const STAFF = [
  ['Nama', 'NIP', 'Honor'],
  ['Budi Santoso', '197001011995031001', 'Rp1.500.000,00'],
  ['Siti Rahayu', '198203042006042003', 'Rp2.750.000,00'],
  ['Andi Wijaya', '199105062015031004', 'Rp950.000,00'],
];
const staff = (context) => {
  context.fillText('Daftar Penerima Honor', 180, 220);
  STAFF.forEach((row, i) => row.forEach((text, k) => context.fillText(text, [180, 620, 1120][k], 320 + i * 60)));
  context.fillText('Honor dibayarkan setelah seluruh berkas dinyatakan lengkap', 180, 620);
};
const gridDoc = await PDFDocument.create();
for (const [paint, tilt] of [[(context) => { table(context); ruled((context.translate(0, 700), context)); }, 0.6], [staff, -0.4]]) {
  const page = gridDoc.addPage([595.4, 842]);
  page.drawImage(await gridDoc.embedJpg(await grainy(sheet(paint, tilt)).encode('jpeg', 80)), { x: 0, y: 0, width: 595.4, height: 842 });
}
const gridPdf = await open(await gridDoc.save());
const grids = await Promise.all(
  [1, 2].map(async (number) => measureScan(await gridPdf.getPage(number), pdfjs.OPS, { engine, createCanvas })),
);
await engine.close();

const rotations = pageNumbers.map((number) => PAGES[number - 1]?.rotation ?? 0);
const result = await addTextLayer(
  source.slice().buffer,
  readings.map(({ lines }, pageIndex) => ({ pageIndex, lines })),
  rotations,
);
const output = await open(result);

/** Text as someone copying it would get it, and where each piece sits in pixels. */
const layerOf = async (number) => {
  const page = await output.getPage(number);
  const viewport = page.getViewport({ scale: DPI / 72 });
  const { items } = await page.getTextContent();
  return {
    text: items.map((item) => item.str + (item.hasEOL ? '\n' : '')).join('').replace(/ +/g, ' ').replace(/ ?\n/g, '\n'),
    items: items.filter((item) => item.str.trim()).map((item) => {
      const [x, y] = viewport.convertToViewportPoint(item.transform[4], item.transform[5]);
      return { text: item.str, x, y };
    }),
  };
};

for (const [index, { name, tilt = 0 }] of PAGES.entries()) {
  console.log(`\nhalaman ${index + 1}: ${name}`);
  const { text, items } = await layerOf(index + 1);
  for (const line of TEXT) checkThat(line, text.split('\n').includes(line), JSON.stringify(text));

  const angle = (tilt * Math.PI) / 180;
  const off = TEXT.map((line, i) => {
    const [dx, dy] = [textAt(i)[0] - W / 2, textAt(i)[1] - H / 2];
    const [x, y] = [
      dx * Math.cos(angle) - dy * Math.sin(angle) + W / 2,
      dx * Math.sin(angle) + dy * Math.cos(angle) + H / 2,
    ];
    const item = items.find((other) => other.text.startsWith(line.split(' ')[0]));
    return item ? Math.hypot(item.x - x, item.y - y) : Infinity;
  });
  checkThat('teks berada tepat di atas tulisannya', Math.max(...off) <= 8, `selisih piksel ${off.map((v) => v.toFixed(1))}`);
}

console.log('\nhalaman 4: tabel dengan sel gabungan');
{
  const { text } = await layerOf(4);
  for (const cell of ['Rekapitulasi Kegiatan Tahun Anggaran 2025', 'Bidang', 'Target', '75%', 'Realisasi', '62,5%']) {
    checkThat(cell, text.includes(cell), JSON.stringify(text));
  }
  const order = ['Lampiran Surat', 'Rekapitulasi', 'Realisasi', 'Demikian'].map((part) => text.indexOf(part));
  checkThat('urutan baca: teks, tabel, teks', order.every((at, i) => at > (order[i - 1] ?? -1)), JSON.stringify(text));
}

console.log('\nhalaman 5 dan 6: teks yang sudah ada');
{
  const footers = (await layerOf(5)).text.split(FOOTER).length - 1;
  checkThat('footer digital tidak digandakan', footers === 1, `muncul ${footers} kali`);
  checkThat('pindaiannya tetap terbaca', (await layerOf(5)).text.includes(TEXT[0]));
  checkThat('halaman yang sudah di-OCR tidak dibaca ulang', !(await isScanned(await output.getPage(1), pdfjs.OPS)));
}

console.log('\ntampilan');
{
  const render = async (pdf, number, rotation) => {
    const page = await pdf.getPage(number);
    const viewport = page.getViewport({ scale: 1, rotation });
    const canvas = createCanvas(Math.ceil(viewport.width), Math.ceil(viewport.height));
    await page.render({ canvas, canvasContext: canvas.getContext('2d'), viewport }).promise;
    return Buffer.from(canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data);
  };
  const equal = [];
  for (const number of pageNumbers) {
    const turn = (await output.getPage(number)).rotate;
    equal.push((await render(scans, number, turn)).equals(await render(output, number, turn)));
  }
  checkThat('setiap halaman tampak sama persis dengan aslinya', equal.every(Boolean), String(equal));
}

console.log('\nPDF pindai -> Word');
{
  const toWord = async (scans, markUncertain) => {
    const { document } = await convertPdfToDocx(letterPdf, [1, 2, 3], {
      pdfjsOps: pdfjs.OPS,
      docx,
      canvas: {
        create: createCanvas,
        encode: async (canvas, format) => new Uint8Array(await canvas.encode(format)),
      },
      scans,
      markUncertain,
    });
    const files = unzipSync(new Uint8Array(await docx.Packer.toBuffer(document)));
    const xml = strFromU8(files['word/document.xml']);
    return {
      xml,
      paragraphs: [...xml.matchAll(/<w:p>.*?<\/w:p>/gs)].map(([source]) => ({
        source,
        text: [...source.matchAll(/<w:t[^>]*>([^<]*)/g)].map((match) => match[1]).join(''),
      })),
    };
  };

  checkThat('hanya halaman pindai yang dibaca', String(chosen) === 'true,true,false', String(chosen));
  const { xml, paragraphs } = await toWord(measured, true);
  const all = (text) => paragraphs.filter((other) => other.text === text);
  const texts = JSON.stringify(paragraphs.map(({ text }) => text));

  checkThat('baris tersambung menjadi satu paragraf utuh', all(OPENING).length === 2 && all(CLOSING).length === 2, texts);
  checkThat('paragrafnya rata kiri-kanan', [...all(OPENING), ...all(CLOSING)].every(({ source }) => source.includes('w:val="both"')));
  checkThat('baris pertama menjorok', all(OPENING).every(({ source }) => /w:firstLine="7\d\d"/.test(source)), all(OPENING)[0]?.source);
  const faces = new Set([...xml.matchAll(/w:ascii="([^"]+)"/g)].map((match) => match[1]));
  checkThat('jenis huruf dikenali', faces.has('Times New Roman') && faces.size <= 2, [...faces].join());
  checkThat('ukuran isi 12 pt', all(OPENING).every(({ source }) => source.includes('<w:sz w:val="24"/>')));
  const titles = all('LAPORAN PELAKSANAAN KEGIATAN').map(({ source }) => source);
  checkThat(
    'judul 14 pt, tebal, di tengah',
    titles.length === 2 && titles.every((t) => t.includes('<w:sz w:val="28"/>') && t.includes('<w:b/>') && t.includes('w:val="center"')),
    titles[0] ?? texts,
  );
  checkThat('isi tidak ikut tebal', all(OPENING).every(({ source }) => !source.includes('<w:b/>')));
  checkThat('tabel menjadi tabel Word', xml.split('<w:tbl>').length - 1 === 2 && all('75,20%').length === 2 && all('Rehabilitasi gedung sekolah').length === 2, texts);
  checkThat('cap dibawa sebagai gambar di belakang teks', xml.split('behindDoc="1"').length - 1 === 2, `${xml.split('<w:drawing>').length - 1} gambar`);
  checkThat('halaman digital tetap dibaca seperti biasa', all('Halaman digital biasa di akhir berkas').length === 1, texts);
  // Word reads a negative distance as an enormous one and breaks the page.
  checkThat('tidak ada jarak negatif', !/w:(before|after|line)="-/.test(xml));

  const doubtful = structuredClone(measured);
  for (const { words } of doubtful[0].lines) for (const word of words) word.uncertain = word.text === 'Sehubungan';
  const marked = (await toWord(doubtful, true)).paragraphs.filter(({ source }) => source.includes('w:highlight w:val="yellow"'));
  checkThat('kata meragukan diberi stabilo', marked.some(({ text }) => text === OPENING), JSON.stringify(marked.map(({ text }) => text)));
  checkThat('stabilo bisa dimatikan', !(await toWord(doubtful, false)).xml.includes('w:highlight'));
}

console.log('\nPDF pindai -> Excel');
{
  const [first, second] = grids.map((page) => buildScanSheet(page, { markUncertain: true }));
  const texts = ({ rows }) => rows.map((row) => row.map((cell) => cell.text));
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

  checkThat(
    'tabel bergaris mengikuti garisnya, teks di sekitarnya di baris sendiri',
    same(texts(first).slice(0, 7), [
      ['Lampiran Surat Keputusan'],
      [],
      ['Rekapitulasi Kegiatan Tahun Anggaran 2025', '', ''],
      ['Bidang', 'Target', '75%'],
      ['', 'Realisasi', '62,5%'],
      [],
      ['Demikian untuk dilaksanakan'],
    ]),
    JSON.stringify(texts(first)),
  );
  checkThat(
    'sel gabungan mendatar dan menurun ikut digabung',
    same(first.merges.slice(0, 2), [
      { row: 2, column: 0, rowSpan: 1, columnSpan: 3 },
      { row: 3, column: 0, rowSpan: 2, columnSpan: 1 },
    ]),
    JSON.stringify(first.merges),
  );
  checkThat('sel kosong berbintik tetap kosong', texts(first).slice(8).flat().every((text) => text === ''), JSON.stringify(texts(first).slice(8)));
  checkThat(
    'kolom tanpa garis dipisah menurut celahnya',
    same(texts(second).slice(0, 6), [['Daftar Penerima Honor'], ...STAFF, ['Honor dibayarkan setelah seluruh berkas dinyatakan lengkap']]),
    JSON.stringify(texts(second)),
  );

  const doubtful = structuredClone(grids[1]);
  for (const { words } of doubtful.lines) for (const word of words) word.uncertain = word.text === 'Budi';
  const marked = (markUncertain) =>
    buildScanSheet(doubtful, { markUncertain }).rows.flat().filter((cell) => cell.marked).map((cell) => cell.text);
  checkThat('sel ragu ditandai, dan bisa dimatikan', same(marked(true), ['Budi Santoso']) && marked(false).length === 0, JSON.stringify(marked(true)));
}

console.log(failures === 0 ? '\nSemua pemeriksaan lolos.\n' : `\n${failures} pemeriksaan GAGAL.\n`);
process.exit(failures === 0 ? 0 : 1);
