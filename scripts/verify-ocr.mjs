/**
 * Guards the reason OCR runs two models: `ind` alone turns "87,5%" into
 * "87,526". Text is drawn with the bundled fonts, so the answer is known and the
 * result does not depend on what is installed.
 *
 * Run: npm run verify:ocr
 */
import { fileURLToPath } from 'node:url';
import { createCanvas, GlobalFonts } from '@napi-rs/canvas';
import { detectGrid, detectSkew, toGray } from '../lib/ocr/grid.ts';
import { mergeReadings } from '../lib/ocr/merge.ts';
import { openOcr } from './ocr-engine.mjs';

let failures = 0;
function checkThat(label, condition, detail = '') {
  console.log(`${condition ? '  PASS' : '  FAIL'}  ${label}`);
  if (!condition) {
    failures++;
    if (detail) console.log(`        ${detail}`);
  }
}

console.log('\nNusaPDF — verifikasi OCR\n');

console.log('penggabungan dua model');
{
  const word = (text, x0, x1, confidence = 90) => ({ text, confidence, box: [x0, 0, x1, 20] });
  const merge = (ind, eng) => mergeReadings([ind], [eng])[0].map((w) => w.text + (w.uncertain ? '?' : ''));
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

  checkThat('persen diambil dari eng', same(merge([word('87,526', 0, 60)], [word('87,5%', 0, 60)]), ['87,5%']));
  checkThat('digit yang berbeda ditandai', same(merge([word('81,526', 0, 60)], [word('87,5%', 0, 60)]), ['87,5%?']));
  checkThat('angka biasa tidak diubah jadi persen', same(merge([word('7096', 0, 60)], [word('7096', 0, 60)]), ['7096']));
  checkThat('selain celah, ind yang dipakai', same(merge([word('199903', 0, 60)], [word('189903', 0, 60)]), ['199903?']));
  checkThat(
    'satu kata ind untuk beberapa kata eng tidak hilang atau berulang',
    same(merge([word('4596«10096', 0, 100)], [word('45%', 0, 30), word('=', 40, 50), word('100%', 60, 100)]).map((t) => t.replace('?', '')), ['45%', '=', '100%']),
  );
}

const W = 1700;
const H = 760;
const draw = (paint, tilt = 0) => {
  const canvas = createCanvas(W, H);
  const context = canvas.getContext('2d');
  context.fillStyle = '#fff';
  context.fillRect(0, 0, W, H);
  context.fillStyle = '#000';
  context.rotate((tilt * Math.PI) / 180);
  paint(context);
  return { canvas, gray: toGray(context.getImageData(0, 0, W, H).data, W, H) };
};

console.log('\nkemiringan dan garis tabel');
{
  const table = (context) => {
    for (const y of [100, 220, 340, 460]) context.fillRect(100, y, 1400, 3);
    for (const x of [100, 500, 1000, 1500]) context.fillRect(x, 100, 3, 363);
  };
  const skew = detectSkew(draw(table, 1.2).gray);
  checkThat('kemiringan 1,2° terukur', Math.abs(skew - 1.2) <= 0.1, `terukur ${skew.toFixed(2)}°`);
  const grid = detectGrid(draw(table).gray);
  checkThat('4 garis baris dan 4 garis kolom', grid?.rows.length === 4 && grid?.columns.length === 4, JSON.stringify(grid));
}

console.log('\nmembaca teks');
{
  GlobalFonts.registerFromPath(fileURLToPath(new URL('../public/fonts/LiberationSans-Regular.ttf', import.meta.url)), 'Uji');
  const truth = [
    'Realisasi keuangan mencapai 87,5% dari pagu anggaran',
    'Progres fisik 100% dan progres keuangan 95,42%',
    'Kenaikan sebesar 3% (tiga persen) per tahun',
    'Sekitar 0,5% s.d. 1,5% dari nilai kontrak',
    'Nilai 96 dan 7096 bukan persentase',
    'Peraturan Menteri Nomor 12 Tahun 2025',
  ];
  const { canvas, gray } = draw((context) => {
    context.font = '44px Uji';
    truth.forEach((line, index) => context.fillText(line, 120, 130 + index * 100));
  });

  checkThat('halaman teks tidak dikira tabel', detectGrid(gray) === null);

  const ocr = await openOcr();
  const { ind, merged } = await ocr.read(await canvas.encode('png'));
  await ocr.close();
  const text = (lines) => lines.map((line) => line.map((word) => word.text).join(' '));
  const got = text(merged);
  truth.forEach((line) => checkThat(line, got.includes(line), `terbaca: ${got.join(' | ')}`));
  checkThat(
    'celah model ind masih ada (bila tidak, model kedua tak lagi diperlukan)',
    !text(ind).join(' ').includes('%'),
  );
}

console.log(failures === 0 ? '\nSemua pemeriksaan lolos.\n' : `\n${failures} pemeriksaan GAGAL.\n`);
process.exit(failures === 0 ? 0 : 1);
