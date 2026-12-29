/**
 * Exercises the hand-rolled OOXML readers/writers and the PDF layout engine.
 *
 * These are the highest-risk pieces of the conversion work: a subtly malformed
 * .xlsx opens as "unreadable content" in Excel with no clue why, and a slide
 * parser that silently drops shapes looks like an empty deck.
 *
 * DOMParser comes from linkedom, since Node has no DOM.
 *
 * Run: npm run verify:office
 */
import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { DOMParser } from 'linkedom';
import { PDFDocument } from 'pdf-lib';
import { strToU8, zipSync } from 'fflate';

globalThis.DOMParser = DOMParser;

const { readWorkbook, writeWorkbook } = await import('../lib/office/xlsx.ts');
const { readDeck } = await import('../lib/office/pptx.ts');
const { renderBlocksToPdf, sanitise, A4_PORTRAIT } = await import('../lib/office/pdf-writer.ts');
const { naturalCompare, indexToColumn, columnToIndex } = await import('../lib/office/ooxml.ts');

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

console.log('\nNusaPDF — verifikasi konversi Office\n');

/* ============================================================ ooxml helpers */
console.log('helper ooxml');
{
  check('indeks kolom -> huruf', [0, 25, 26, 27, 701].map(indexToColumn), ['A', 'Z', 'AA', 'AB', 'ZZ']);
  check('huruf -> indeks kolom', ['A1', 'Z9', 'AA10', 'AB1'].map(columnToIndex), [0, 25, 26, 27]);
  check(
    'urutan alami menempatkan slide2 sebelum slide10',
    ['slide10.xml', 'slide2.xml', 'slide1.xml'].sort(naturalCompare),
    ['slide1.xml', 'slide2.xml', 'slide10.xml'],
  );
}

/* ==================================================================== xlsx */
console.log('\nxlsx — tulis lalu baca ulang');
{
  const rows = [
    ['Wilayah', 'Timbulan (ton/hari)', 'Terlayani'],
    ['Kab. Bandung', '1250.5', 'TRUE'],
    ['Kota Cirebon', '430', 'FALSE'],
    ['DKI Jakarta', '7800.25', 'TRUE'],
  ];

  const blob = writeWorkbook([{ name: 'Ringkasan', rows }]);
  const sheets = readWorkbook(await blob.arrayBuffer());

  check('satu lembar terbaca', sheets.length, 1);
  check('nama lembar bertahan', sheets[0].name, 'Ringkasan');
  check('seluruh isi sel bertahan utuh', sheets[0].rows, rows);
}

{
  // Characters that would break the XML if not escaped.
  const rows = [['A & B', '<tag>', '"kutip"', "'apostrof'", 'baris\nbaru']];
  const sheets = readWorkbook(await writeWorkbook([{ name: 'S', rows }]).arrayBuffer());
  check('karakter khusus XML di-escape dengan benar', sheets[0].rows[0], rows[0]);
}

{
  const rows = [['  spasi depan-belakang  ']];
  const sheets = readWorkbook(await writeWorkbook([{ name: 'S', rows }]).arrayBuffer());
  check('spasi tepi tidak dibuang', sheets[0].rows[0][0], '  spasi depan-belakang  ');
}

{
  // Excel refuses names over 31 chars or containing : \ / ? * [ ]
  const long = 'Nama lembar yang sangat panjang sekali melebihi batas';
  const sheets = readWorkbook(
    await writeWorkbook([{ name: long, rows: [['x']] }]).arrayBuffer(),
  );
  checkThat('nama lembar dipangkas ke 31 karakter', sheets[0].name.length <= 31, sheets[0].name);

  const illegal = readWorkbook(
    await writeWorkbook([{ name: 'A/B:C*D?[E]', rows: [['x']] }]).arrayBuffer(),
  );
  checkThat(
    'karakter terlarang pada nama lembar dibersihkan',
    !/[:\\/?*[\]]/.test(illegal[0].name),
    illegal[0].name,
  );
}

{
  const sheets = readWorkbook(
    await writeWorkbook([
      { name: 'Satu', rows: [['a']] },
      { name: 'Dua', rows: [['b']] },
      { name: 'Tiga', rows: [['c']] },
    ]).arrayBuffer(),
  );
  check(
    'beberapa lembar terbaca berurutan',
    sheets.map((s) => [s.name, s.rows[0][0]]),
    [['Satu', 'a'], ['Dua', 'b'], ['Tiga', 'c']],
  );
}

console.log('\nxlsx — angka dan tampilan sel');
{
  const { decimalMarkOf, readNumber } = await import('../lib/office/numbers.ts');
  const { strFromU8, unzipSync } = await import('fflate');
  const read = (text, mark = ',') => {
    const number = readNumber(text, mark);
    return number && [number.value, number.format];
  };

  check('ribuan bertitik', read('1.250.000'), [1250000, '#,##0']);
  check('satu kelompok ribuan bukan desimal', read('1.250'), [1250, '#,##0']);
  check('ribuan dengan desimal', read('1.250,50'), [1250.5, '#,##0.00']);
  check('persen', read('75,24%'), [0.7524, '0.00%']);
  check('rupiah', read('Rp1.500.000,00'), [1500000, '"Rp"#,##0.00']);
  check('negatif', read('-2.400'), [-2400, '#,##0']);
  check('nol koma', read('0,250'), [0.25, '0.000']);
  check('desimal bertitik tetap terbaca', read('1250.5'), [1250.5, '0.0']);
  // Excel keeps fifteen digits and drops leading zeros.
  check('NIP tetap teks', read('197001011995031001'), null);
  check('nomor telepon tetap teks', read('081234567890'), null);
  check('kode berawalan nol tetap teks', read('0123'), null);
  for (const text of ['1.2.3', '12/2025', '01 Juli 2026', '1.25.000', '-', '%', '5,', '']) {
    check(`bukan angka: "${text}"`, read(text), null);
  }
  check('kebiasaan Indonesia bila tidak ada petunjuk', decimalMarkOf(['1.250', '7']), ',');
  check('kebiasaan Inggris dikenali dari angka lain', decimalMarkOf(['1.250', '1,250,000', '75.24%']), '.');
  check('dan dipakai untuk angka yang taksa', read('1,250', '.'), [1250, '#,##0']);

  const blob = writeWorkbook([
    {
      name: 'S',
      rows: [[{ text: 'Judul', bordered: true }, { text: '', bordered: true }], [{ text: '75,24%', bordered: true, marked: true }, '197001011995031001']],
      merges: [{ row: 0, column: 0, rowSpan: 1, columnSpan: 2 }],
      widths: [20, 12],
    },
  ]);
  const files = unzipSync(new Uint8Array(await blob.arrayBuffer()));
  const sheet = strFromU8(files['xl/worksheets/sheet1.xml']);
  const styles = strFromU8(files['xl/styles.xml']);
  checkThat('sel gabungan ditulis', sheet.includes('<mergeCell ref="A1:B1"/>'), sheet);
  checkThat('lebar kolom ditulis sebelum isinya', sheet.indexOf('<cols>') > 0 && sheet.indexOf('<cols>') < sheet.indexOf('<sheetData>'));
  const styleOf = (reference) => {
    const id = Number(new RegExp(`r="${reference}" s="(\\d+)"`).exec(sheet)?.[1] ?? 0);
    return [...styles.split('<cellXfs')[1].matchAll(/<xf [^>]*>/g)][id][0];
  };
  checkThat('sel ragu berwarna kuning, yang lain tidak', styleOf('A2').includes('fillId="2"') && styleOf('A1').includes('fillId="0"'), styleOf('A2'));
  checkThat('format persen terpasang', styles.includes('formatCode="0.00%"') && styleOf('A2').includes('numFmtId="164"'), styles);
  check('NIP tersimpan utuh', readWorkbook(await blob.arrayBuffer())[0].rows[1][1], '197001011995031001');
}

console.log('\nxlsx — membaca berkas gaya Excel asli');
{
  // Excel writes shared strings and skips empty cells rather than emitting
  // them, so the reader has to place cells by their `r` reference.
  const files = {
    'xl/workbook.xml':
      '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels':
      '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="ws" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/sharedStrings.xml':
      '<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>Nama</t></si><si><r><t>Nilai </t></r><r><t>Akhir</t></r></si></sst>',
    'xl/worksheets/sheet1.xml':
      '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
      '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>Budi</t></is></c><c r="C2"><v>88</v></c></row>' +
      '<row r="3"><c r="A3"><v>3.5</v></c><c r="B3" t="b"><v>1</v></c></row>' +
      '</sheetData></worksheet>',
  };

  const buffer = zipSync(
    Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)])),
  );
  const sheets = readWorkbook(buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength));

  check('nama lembar dari workbook.xml', sheets[0].name, 'Data');
  check('shared string terbaca', sheets[0].rows[0][0], 'Nama');
  check('shared string multi-run digabung', sheets[0].rows[0][2], 'Nilai Akhir');
  check('sel kosong yang dilewati tetap menjaga posisi kolom', sheets[0].rows[0][1], '');
  check('inlineStr terbaca', sheets[0].rows[1][0], 'Budi');
  check('angka terbaca', sheets[0].rows[2][0], '3.5');
  check('boolean jadi TRUE', sheets[0].rows[2][1], 'TRUE');
}

/* ==================================================================== pptx */
console.log('\npptx — membaca slide');
{
  const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

  // Shapes are deliberately authored out of reading order: the body is listed
  // first, the title second, with the title positioned higher on the slide.
  const slide = (bodyLines, title) =>
    `<?xml version="1.0"?><p:sld ${P} ${A}><p:cSld><p:spTree>
      <p:sp><p:spPr><a:xfrm><a:off x="0" y="3000000"/></a:xfrm></p:spPr><p:txBody>
        ${bodyLines.map((l) => `<a:p><a:r><a:t>${l}</a:t></a:r></a:p>`).join('')}
      </p:txBody></p:sp>
      <p:sp><p:spPr><a:xfrm><a:off x="0" y="500000"/></a:xfrm></p:spPr><p:txBody>
        <a:p><a:r><a:t>${title}</a:t></a:r></a:p>
      </p:txBody></p:sp>
    </p:spTree></p:cSld></p:sld>`;

  const files = {
    'ppt/presentation.xml': `<?xml version="1.0"?><p:presentation ${P} ${A}><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`,
    'ppt/slides/slide1.xml': slide(['Poin pertama', 'Poin kedua'], 'Judul Satu'),
    'ppt/slides/slide2.xml': slide(['Isi dua'], 'Judul Dua'),
    'ppt/slides/slide10.xml': slide(['Isi sepuluh'], 'Judul Sepuluh'),
  };

  const buffer = zipSync(
    Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)])),
  );
  const deck = readDeck(buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength));

  check('seluruh slide terbaca', deck.slides.length, 3);
  check(
    'slide10 diurutkan setelah slide2',
    deck.slides.map((s) => s.shapes[0].lines[0]),
    ['Judul Satu', 'Judul Dua', 'Judul Sepuluh'],
  );
  check('shape diurutkan dari atas ke bawah, bukan urutan XML', deck.slides[0].shapes[0].lines, [
    'Judul Satu',
  ]);
  check('isi slide lengkap', deck.slides[0].shapes[1].lines, ['Poin pertama', 'Poin kedua']);
  check('ukuran slide dikonversi EMU ke poin', [deck.widthPt, deck.heightPt], [960, 540]);
}

{
  // Runs split mid-sentence by formatting must be rejoined.
  const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const files = {
    'ppt/presentation.xml': `<?xml version="1.0"?><p:presentation ${P}><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`,
    'ppt/slides/slide1.xml': `<?xml version="1.0"?><p:sld ${P} ${A}><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Anggaran </a:t></a:r><a:r><a:t>naik</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
  };
  const buffer = zipSync(
    Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)])),
  );
  const deck = readDeck(buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength));

  check('run yang terpotong digabung kembali', deck.slides[0].shapes[0].lines, ['Anggaran naik']);
  check('rasio 4:3 terbaca', [deck.widthPt, deck.heightPt], [720, 540]);
}

/* ============================================================== pdf-writer */
console.log('\npdf-writer');
{
  check('kutip miring dipetakan ke ASCII', sanitise('“halo” — ‘dunia’…'), '"halo" - \'dunia\'...');
  // Iteration is per code point, so an astral character such as an emoji
  // becomes a single '?', not one per UTF-16 unit.
  check('karakter di luar WinAnsi diganti', sanitise('emoji 😀 di sini'), 'emoji ? di sini');
  check('dua emoji jadi dua tanda tanya', sanitise('😀😀'), '??');
  checkThat('huruf beraksen dipertahankan', sanitise('Café Ångström') === 'Café Ångström');
}

{
  const bytes = await renderBlocksToPdf(
    [
      { type: 'heading', level: 1, text: 'Laporan Tahunan' },
      { type: 'paragraph', text: 'Ringkasan singkat mengenai capaian tahun ini.' },
      { type: 'list', ordered: true, items: ['Poin satu', 'Poin dua'] },
      { type: 'pagebreak' },
      { type: 'table', headerRow: true, rows: [['Wilayah', 'Nilai'], ['Bandung', '1.250']] },
    ],
    { page: A4_PORTRAIT, title: 'Uji', pageNumbers: true },
  );

  const doc = await PDFDocument.load(bytes);
  check('pagebreak menghasilkan halaman kedua', doc.getPageCount(), 2);
  check('ukuran halaman A4', [Math.round(doc.getPage(0).getWidth()), Math.round(doc.getPage(0).getHeight())], [595, 842]);
  check('judul dokumen tersimpan', doc.getTitle(), 'Uji');
}

{
  // A paragraph long enough to force pagination, plus an unbreakable token.
  const bytes = await renderBlocksToPdf(
    [
      { type: 'paragraph', text: 'Kalimat panjang yang berulang. '.repeat(400) },
      { type: 'paragraph', text: 'x'.repeat(500) },
    ],
    { page: A4_PORTRAIT },
  );
  const doc = await PDFDocument.load(bytes);
  checkThat('teks panjang terpaginasi otomatis', doc.getPageCount() > 2, `halaman: ${doc.getPageCount()}`);
}

{
  // Many columns must shrink to fit rather than run off the page.
  const header = Array.from({ length: 15 }, (_, i) => `Kolom ${i + 1}`);
  const row = Array.from({ length: 15 }, (_, i) => `Nilai ${i + 1}`);
  const bytes = await renderBlocksToPdf([{ type: 'table', headerRow: true, rows: [header, row] }], {
    page: A4_PORTRAIT,
  });
  const doc = await PDFDocument.load(bytes);
  checkThat('tabel lebar tetap menghasilkan PDF valid', doc.getPageCount() >= 1);
}

/* ------------------------------------------------- table frame (the bug) -- */
console.log('\npdf-writer — kerangka tabel');

/** Inflates a page's content stream so drawing operators can be counted. */
async function pageOperators(bytes, pageIndex = 0) {
  const doc = await PDFDocument.load(bytes);
  const page = doc.getPage(pageIndex);
  const contents = page.node.Contents();
  const streams = contents?.asArray?.() ?? [contents];
  let text = '';

  for (const ref of streams) {
    const stream = doc.context.lookup(ref);
    if (!stream?.getContents) continue;
    let raw = Buffer.from(stream.getContents());
    try {
      raw = inflateSync(raw);
    } catch (error) {
      // Only a genuine "not deflate data" is expected here. A bare `catch {}`
      // once swallowed a ReferenceError from a missing import and left this
      // reading compressed bytes, which quietly made every assertion below
      // meaningless.
      if (error instanceof ReferenceError || error instanceof TypeError) throw error;
    }
    text += raw.toString('latin1');
  }

  return text;
}

{
  const rows = [
    ['Wilayah', 'Timbulan', 'Terlayani'],
    ['Kab. Bandung', '1.250', '79%'],
    ['Kota Cirebon', '430', '64%'],
  ];

  const withTable = await renderBlocksToPdf([{ type: 'table', headerRow: true, rows }], {
    page: A4_PORTRAIT,
  });
  const withoutTable = await renderBlocksToPdf(
    [{ type: 'paragraph', text: 'Wilayah Timbulan Terlayani' }],
    { page: A4_PORTRAIT },
  );

  const ops = await pageOperators(withTable);
  const plainOps = await pageOperators(withoutTable);

  // `S` strokes a path; a table with 3 columns and 3 rows needs many of them.
  // The original bug drew exactly one rule, so counting is what distinguishes
  // "has a frame" from "looks vaguely aligned".
  const strokes = (ops.match(/\bS\b/g) ?? []).length;
  const plainStrokes = (plainOps.match(/\bS\b/g) ?? []).length;

  checkThat(
    'tabel menggambar banyak garis (kerangka), bukan satu',
    strokes >= 10,
    `stroke pada tabel: ${strokes}`,
  );
  checkThat(
    'paragraf biasa tidak menggambar garis',
    plainStrokes === 0,
    `stroke pada paragraf: ${plainStrokes}`,
  );
  // pdf-lib emits rectangles as an explicit path closed with `h` and filled
  // with `f`, not as the `re` shorthand — so the fill colour is what proves the
  // header band is there.
  checkThat(
    'baris header diberi latar berwarna',
    ops.includes('0.953 0.941 0.933 rg') && /\bf\b/.test(ops),
  );
}

{
  // A table taller than the page must repeat its header, otherwise the
  // continuation is a grid of unlabelled numbers.
  const rows = [['Wilayah', 'Nilai']];
  for (let i = 1; i <= 90; i++) rows.push([`Wilayah ${i}`, String(i * 10)]);

  const bytes = await renderBlocksToPdf([{ type: 'table', headerRow: true, rows }], {
    page: A4_PORTRAIT,
  });
  const doc = await PDFDocument.load(bytes);

  checkThat('tabel panjang terpaginasi', doc.getPageCount() >= 2, `halaman: ${doc.getPageCount()}`);

  const secondPage = await pageOperators(bytes, 1);
  // Header text is hex-encoded in the content stream.
  const headerHex = Buffer.from('Wilayah', 'latin1').toString('hex').toUpperCase();
  checkThat(
    'header diulang di halaman berikutnya',
    secondPage.toUpperCase().includes(headerHex),
  );
}

/* -------------------------------------------------------------- images --- */
console.log('\npdf-writer — gambar');
{
  // Smallest possible valid PNG: 1x1 red.
  const png =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

  const bytes = await renderBlocksToPdf(
    [{ type: 'paragraph', text: 'Sebelum gambar' }, { type: 'image', dataUrl: png }],
    { page: A4_PORTRAIT },
  );

  const raw = Buffer.from(bytes).toString('latin1');
  checkThat('gambar tersisip sebagai XObject', raw.includes('/Image'), 'tidak ada /Image di PDF');

  const ops = await pageOperators(bytes);
  checkThat('gambar benar-benar digambar (operator Do)', /\bDo\b/.test(ops));
}

{
  // EMF/WMF are common in Word (pasted charts) and cannot be embedded. They
  // must leave a visible note, not vanish.
  const bytes = await renderBlocksToPdf(
    [{ type: 'image', dataUrl: 'data:image/x-emf;base64,AAAA' }],
    { page: A4_PORTRAIT },
  );
  const ops = await pageOperators(bytes);
  const hex = Buffer.from('tidak didukung', 'latin1').toString('hex').toUpperCase();
  checkThat('format gambar tak didukung meninggalkan catatan', ops.toUpperCase().includes(hex));
}

{
  const bytes = await renderBlocksToPdf(
    [{ type: 'image', dataUrl: 'bukan-data-uri' }],
    { page: A4_PORTRAIT },
  );
  const doc = await PDFDocument.load(bytes);
  checkThat('data URI rusak tidak menggagalkan konversi', doc.getPageCount() === 1);
}

/* =========================================================== PDF -> Excel */
console.log('\nPDF -> Excel — tabel bergaris');
{
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { StandardFonts } = await import('pdf-lib');
  const { readPageContent } = await import('../lib/pdf/page-content.ts');
  const { readRuledTables } = await import('../lib/office/pdf-to-docx/layout.ts');
  const { layOutSheet } = await import('../lib/office/sheet-layout.ts');
  const H = 842;
  const HALF = 0.25;

  /** Draws a page, then lays it out the way PDF to Excel does. */
  const sheetOf = async (paint) => {
    const pdf = await PDFDocument.create();
    const font = await pdf.embedFont(StandardFonts.Helvetica);
    const page = pdf.addPage([595, H]);
    const bar = (x0, y0, x1, y1) => page.drawRectangle({ x: x0, y: H - y1, width: x1 - x0, height: y1 - y0 });
    paint({
      text: (text, x, y) => page.drawText(text, { x, y: H - y, size: 10, font }),
      centered: (text, x0, x1, y) => page.drawText(text, { x: (x0 + x1 - font.widthOfTextAtSize(text, 10)) / 2, y: H - y, size: 10, font }),
      across: (y, x0, x1) => bar(x0, y - HALF, x1, y + HALF),
      down: (x, y0, y1) => bar(x - HALF, y0, x + HALF, y1),
    });
    const { promise } = pdfjs.getDocument({ data: await pdf.save(), verbosity: 0 });
    const ruled = readRuledTables(await readPageContent(await (await promise).getPage(1), pdfjs.OPS));
    return ruled && layOutSheet(ruled.lines, ruled.tables);
  };
  const texts = (sheet) => sheet?.rows.map((row) => row.map((cell) => cell.text));

  const merged = await sheetOf(({ text, centered, across, down }) => {
    text('Rekapitulasi anggaran', 72, 80);
    for (const y of [100, 140, 180, 200]) across(y, 72, 500);
    across(120, 220, 400);
    for (const x of [72, 220, 400, 500]) down(x, 100, 200);
    down(310, 120, 200);
    centered('Uraian', 72, 220, 124);
    centered('Pagu dan realisasi', 220, 400, 114);
    centered('Pagu', 220, 310, 134);
    centered('Realisasi', 310, 400, 134);
    centered('Persen', 400, 500, 124);
    text('Pembangunan sistem', 76, 154);
    text('penyediaan air minum', 76, 168);
    text('1.250.000', 255, 154);
    text('940.500', 355, 154);
    text('75,24%', 440, 154);
    text('Persampahan', 76, 194);
    text('2.400', 270, 194);
    text('77,08%', 440, 194);
    text('Sumber: laporan bulanan', 72, 230);
  });
  check('judul rata tengah dan teks terbungkus masuk ke selnya', texts(merged), [
    ['Rekapitulasi anggaran'],
    [],
    ['Uraian', 'Pagu dan realisasi', '', 'Persen'],
    ['', 'Pagu', 'Realisasi', ''],
    ['Pembangunan sistem penyediaan air minum', '1.250.000', '940.500', '75,24%'],
    ['Persampahan', '2.400', '', '77,08%'],
    [],
    ['Sumber: laporan bulanan'],
  ]);
  check('sel gabungan ikut digabung', merged?.merges, [
    { row: 2, column: 0, rowSpan: 2, columnSpan: 1 },
    { row: 2, column: 1, rowSpan: 1, columnSpan: 2 },
    { row: 2, column: 3, rowSpan: 2, columnSpan: 1 },
  ]);

  // A common style: the heading is boxed, the body has upright rules only.
  const upright = await sheetOf(({ text, across, down }) => {
    for (const y of [100, 120, 190]) across(y, 72, 500);
    for (const x of [72, 220, 360, 500]) down(x, 100, 190);
    ['Nama', 'NIP', 'Honor'].forEach((heading, k) => text(heading, [76, 224, 364][k], 114));
    [['Budi Santoso', '197001011995031001', '1.500.000'], ['Siti Rahayu', '198203042006042003', '2.750.000'], ['Andi Wijaya', '', '950.000']].forEach((row, i) =>
      row.forEach((value, k) => value && text(value, [76, 224, 364][k], 136 + i * 18)),
    );
  });
  check('badan tabel tanpa garis mendatar dipecah per baris', texts(upright), [
    ['Nama', 'NIP', 'Honor'],
    ['Budi Santoso', '197001011995031001', '1.500.000'],
    ['Siti Rahayu', '198203042006042003', '2.750.000'],
    ['Andi Wijaya', '', '950.000'],
  ]);

  // The last row has no upright rules, though its text keeps to the columns.
  const open = await sheetOf(({ text, across, down }) => {
    for (const y of [100, 120, 140]) across(y, 72, 500);
    for (const x of [72, 500]) down(x, 100, 140);
    for (const x of [220, 360]) down(x, 100, 120);
    ['Bidang', 'Target', 'Capaian'].forEach((heading, k) => text(heading, [76, 224, 364][k], 114));
    ['Air minum', '80%', '75%'].forEach((value, k) => text(value, [76, 224, 364][k], 134));
  });
  check('garis tegak yang hilang tidak menyatukan kolom', [texts(open), open?.merges], [
    [['Bidang', 'Target', 'Capaian'], ['Air minum', '80%', '75%']],
    [],
  ]);

  // Word draws a border piece by piece around the margins of a cell.
  const pieces = await sheetOf(({ text, across, down }) => {
    for (const y of [100, 120, 140]) across(y, 72, 400);
    for (const x of [72, 220, 400]) for (const y of [100, 120]) {
      down(x, y + 0.3, y + 2.5);
      down(x, y + 2.5, y + 19.7);
    }
    text('Kode', 76, 114);
    text('0123', 224, 114);
    text('Kelas', 76, 134);
    text('7', 224, 134);
  });
  check('garis tepi yang terputus-putus tetap satu tabel', texts(pieces), [['Kode', '0123'], ['Kelas', '7']]);

  check('halaman tanpa tabel bergaris dibiarkan ke cara lama', await sheetOf(({ text, across }) => { text('Paragraf biasa', 72, 100); across(110, 72, 200); }), null);
}

/* ============================================================ PDF -> Word */
console.log('\nPDF -> Word — rekonstruksi tata letak');
{
  const { parseFontName } = await import('../lib/pdf/page-content.ts');
  check('nama font subset + gaya PostScript', parseFontName('BCDEEE+Arial-BoldMT'), {
    family: 'Arial',
    bold: true,
    italic: false,
  });
  check('bobot yang bagi Word adalah keluarga sendiri', parseFontName('ABCDEF+Calibri-Light').family, 'Calibri Light');
  check('CamelCase jadi nama keluarga berspasi', parseFontName('TimesNewRomanPS-BoldItalicMT'), {
    family: 'Times New Roman',
    bold: true,
    italic: true,
  });
  check('Arial Narrow tetap keluarganya sendiri', parseFontName('ArialNarrow').family, 'Arial Narrow');
}

{
  const { unzipSync, strFromU8 } = await import('fflate');
  const { createCanvas } = await import('@napi-rs/canvas');
  const docx = await import('docx');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertPdfToDocx } = await import('../lib/office/pdf-to-docx/index.ts');
  const { StandardFonts, rgb } = await import('pdf-lib');

  // A fixture with the structures that used to go missing: a bold heading,
  // a ruled table with a merged cell and a shaded header, a picture, and a
  // footer with a page number on every page.
  const pdf = await PDFDocument.create();
  const regular = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const swatch = createCanvas(60, 40);
  const context = swatch.getContext('2d');
  context.fillStyle = '#cc3300';
  context.fillRect(0, 0, 60, 40);
  const picture = await pdf.embedPng(await swatch.encode('png'));

  const H = 842;
  const ink = rgb(0, 0, 0);
  const line = (page, x0, y0, x1, y1) =>
    page.drawRectangle({ x: x0, y: H - y1, width: x1 - x0, height: y1 - y0, color: ink });

  for (let n = 1; n <= 2; n++) {
    const page = pdf.addPage([595, H]);
    page.drawText('Laporan uji', { x: 72, y: 50, size: 10, font: regular });
    page.drawText(String(n), { x: 517, y: 50, size: 10, font: regular });
    page.drawRectangle({ x: 72, y: 64, width: 451, height: 2, color: rgb(0.5, 0.23, 0.04) });
    // Body text at the margin, as every real page has.
    for (const [index, y] of [600, 616, 632].entries()) {
      page.drawText(`Baris isi ${index + 1} yang cukup panjang untuk mewakili teks badan dokumen pada halaman ini.`, {
        x: 72,
        y: H - y,
        size: 11,
        font: regular,
      });
    }

    if (n === 1) {
      page.drawText('BAB I PENDAHULUAN', { x: 72, y: H - 90, size: 14, font: bold });

      const xs = [72, 200, 350, 523];
      const ys = [120, 142, 164, 186];
      // Header shading first, then the rules on top — Word's own order.
      page.drawRectangle({ x: 72, y: H - 142, width: 451, height: 22, color: rgb(0.675, 0.725, 0.792) });
      for (const y of ys) line(page, 72, y - 0.25, 523, y + 0.25);
      for (const [index, x] of xs.entries()) {
        // No rule between the first two columns on the last row: a merged cell.
        const inner = index === 1;
        line(page, x - 0.25, ys[0], x + 0.25, inner ? ys[2] : ys[3]);
      }

      const cell = (text, x, y, font = regular) => page.drawText(text, { x: x + 5, y: H - y, size: 10, font });
      cell('No', 72, 135, bold);
      cell('Nama', 200, 135, bold);
      cell('Nilai', 350, 135, bold);
      cell('1', 72, 157);
      cell('Alpha', 200, 157);
      cell('10', 350, 157);
      cell('Beta digabung', 72, 179);
      cell('20', 350, 179);

      page.drawImage(picture, { x: 72, y: H - 320, width: 120, height: 80 });
    } else {
      page.drawText('Halaman dua', { x: 72, y: H - 90, size: 11, font: regular });
    }
  }

  const bytes = await pdf.save();
  const loaded = await pdfjs.getDocument({ data: new Uint8Array(bytes) }).promise;

  const { document, sections } = await convertPdfToDocx(loaded, [1, 2], {
    pdfjsOps: pdfjs.OPS,
    docx,
    canvas: {
      create: (width, height) => createCanvas(width, height),
      encode: async (canvas, format) => new Uint8Array(await canvas.encode(format === 'png' ? 'png' : 'jpeg')),
    },
  });

  const files = unzipSync(new Uint8Array(await docx.Packer.toBuffer(document)));
  const body = strFromU8(files['word/document.xml']);
  const footers = Object.keys(files)
    .filter((name) => /^word\/footer\d*\.xml$/.test(name))
    .map((name) => strFromU8(files[name]))
    .join('');

  checkThat('tabel bergaris menjadi tabel Word', body.includes('<w:tbl>'));
  checkThat('sel gabungan dipertahankan (gridSpan)', /<w:gridSpan w:val="2"\/>/.test(body));
  checkThat('arsiran sel terbawa', /w:fill="ACB9CA"/i.test(body));
  checkThat('isi sel ada di tabel', body.includes('Alpha') && body.includes('Beta digabung'));
  checkThat('judul tetap tebal', /<w:b\/>/.test(body) && body.includes('BAB I PENDAHULUAN'));
  checkThat('gambar ikut tersisip', Object.keys(files).some((name) => name.startsWith('word/media/')));
  checkThat('footer berulang jadi footer Word dengan nomor halaman', footers.includes('Laporan uji') && /PAGE/.test(footers));
  checkThat('footer tidak terduplikasi di badan dokumen', !body.includes('Laporan uji'));
  checkThat('halaman 2 dimulai di halaman baru', body.includes('<w:pageBreakBefore/>'));
  check('margin kiri terbaca dari halaman', sections[0].margins.left, 72);
}

/* ================================================ PDF -> Word, hasil pindai */
console.log('\nPDF -> Word — gambar JBIG2 dari pemindai');
{
  const { existsSync } = await import('node:fs');
  const { fileURLToPath } = await import('node:url');
  // The folder the site serves, so a decoder missing from the copy step fails here.
  const decoders = fileURLToPath(new URL('../public/pdfjs-wasm/', import.meta.url)).replaceAll('\\', '/');

  if (!existsSync(decoders)) {
    console.log('  LEWAT  public/pdfjs-wasm belum dibuat (jalankan npm run build)');
  } else {
    const { PDFName, concatTransformationMatrix, drawObject, popGraphicsState, pushGraphicsState } =
      await import('pdf-lib');
    const { createCanvas, loadImage } = await import('@napi-rs/canvas');
    const { strFromU8, unzipSync } = await import('fflate');
    const docx = await import('docx');
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const { convertPdfToDocx } = await import('../lib/office/pdf-to-docx/index.ts');

    // The smallest valid JBIG2 image: a page-information segment alone, 64x64,
    // with "default pixel = black" set. Undecoded, the page stays white.
    const u32 = (n) => [n >>> 24, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
    const jbig2 = new Uint8Array([
      ...u32(0), 48, 0, 1, ...u32(19),
      ...u32(64), ...u32(64), ...u32(0), ...u32(0), 0x04, 0, 0,
    ]);

    const source = await PDFDocument.create();
    const page = source.addPage([595, 842]);
    const image = source.context.register(
      source.context.stream(jbig2, {
        Type: 'XObject', Subtype: 'Image', Width: 64, Height: 64,
        BitsPerComponent: 1, ColorSpace: 'DeviceGray', Filter: 'JBIG2Decode',
      }),
    );
    page.node.setXObject(PDFName.of('Scan'), image);
    page.pushOperators(
      pushGraphicsState(),
      concatTransformationMatrix(595, 0, 0, 842, 0, 0),
      drawObject('Scan'),
      popGraphicsState(),
    );

    const pdf = await pdfjs.getDocument({ data: new Uint8Array(await source.save()), wasmUrl: decoders }).promise;
    const { document } = await convertPdfToDocx(pdf, [1], {
      pdfjsOps: pdfjs.OPS,
      docx,
      canvas: {
        create: (width, height) => createCanvas(width, height),
        encode: async (canvas, format) => new Uint8Array(await canvas.encode(format === 'png' ? 'png' : 'jpeg')),
      },
    });

    const files = unzipSync(new Uint8Array(await docx.Packer.toBuffer(document)));
    const media = Object.keys(files).find((name) => /^word\/media\/.+/.test(name));
    checkThat('halaman pindai masuk sebagai gambar', Boolean(media));
    checkThat(
      'halaman pindai ditempatkan dari tepi kertas, bukan dari margin',
      /<wp:positionH relativeFrom="page">/.test(strFromU8(files['word/document.xml'])),
    );

    if (media) {
      const picture = await loadImage(Buffer.from(files[media]));
      const canvas = createCanvas(picture.width, picture.height);
      const context = canvas.getContext('2d');
      context.drawImage(picture, 0, 0);
      const [red] = context.getImageData(picture.width >> 1, picture.height >> 1, 1, 1).data;
      checkThat('isi pindaian JBIG2 tidak hilang', red < 40, `merah di tengah halaman = ${red}`);
    }
  }
}

/* ============================================================ Word -> PDF */
console.log('\nWord -> PDF — tata letak ala Word');
{
  const docx = await import('docx');
  const { createCanvas } = await import('@napi-rs/canvas');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');
  const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ImageRun, Footer, PageNumber, AlignmentType, LineRuleType, ShadingType, LevelFormat, HeadingLevel } = docx;

  const swatch = createCanvas(80, 40);
  swatch.getContext('2d').fillStyle = '#2255aa';
  swatch.getContext('2d').fillRect(0, 0, 80, 40);
  const png = await swatch.encode('png');

  const body = 'Pelaksanaan kegiatan selama periode Januari hingga Februari menunjukkan bahwa dukungan asisten tenaga ahli memberikan kontribusi nyata terhadap fungsi Subdirektorat Data dan Sistem Informasi.';
  const cell = (text, fill) =>
    new TableCell({
      children: [new Paragraph({ children: [new TextRun({ text, font: 'Arial', size: 20 })] })],
      shading: fill ? { fill, type: ShadingType.CLEAR, color: 'auto' } : undefined,
    });

  const source = new Document({
    numbering: {
      config: [{ reference: 'angka', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }],
    },
    sections: [
      {
        properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
        footers: { default: new Footer({ children: [new Paragraph({ children: [new TextRun({ text: 'Halaman ', font: 'Arial' }), new TextRun({ children: [PageNumber.CURRENT], font: 'Arial' })] })] }) },
        children: [
          new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: 'BAB I PENDAHULUAN', bold: true, font: 'Arial', size: 28 })] }),
          new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { line: 360, lineRule: LineRuleType.AUTO }, children: [new TextRun({ text: body, font: 'Times New Roman', size: 24 })] }),
          new Paragraph({ numbering: { reference: 'angka', level: 0 }, children: [new TextRun({ text: 'Butir pertama', font: 'Arial', size: 24 })] }),
          new Paragraph({ numbering: { reference: 'angka', level: 0 }, children: [new TextRun({ text: 'Butir kedua', font: 'Arial', size: 24 })] }),
          new Table({
            width: { size: 9000, type: WidthType.DXA },
            columnWidths: [3000, 6000],
            rows: [new TableRow({ children: [cell('Kolom A', 'ACB9CA'), cell('Kolom B')] }), new TableRow({ children: [cell('Alpha'), cell('Beta')] })],
          }),
          new Paragraph({ children: [new ImageRun({ type: 'png', data: png, transformation: { width: 120, height: 60 } })] }),
          new Paragraph({ pageBreakBefore: true, children: [new TextRun({ text: 'Halaman kedua dimulai di sini.', font: 'Calibri', size: 22 })] }),
        ],
      },
    ],
  });

  const docxBytes = await Packer.toBuffer(source);
  const loaded = [];
  const pdfBytes = await convertDocxToPdf(docxBytes.buffer.slice(docxBytes.byteOffset, docxBytes.byteOffset + docxBytes.byteLength), {
    loadFont: async (file) => {
      loaded.push(file);
      return new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
    },
  });

  const pdf = await pdfjs.getDocument({ data: new Uint8Array(pdfBytes) }).promise;
  const pageText = async (n) => (await (await pdf.getPage(n)).getTextContent()).items.map((item) => item.str).join(' ').replace(/\s+/g, ' ');
  const first = await pageText(1);
  const second = pdf.numPages >= 2 ? await pageText(2) : '';

  check('page break memulai halaman baru', pdf.numPages, 2);
  checkThat('judul dan isi terbawa', first.includes('BAB I PENDAHULUAN') && first.includes('Subdirektorat'));
  checkThat('penomoran daftar dihitung', /1\.\s*Butir pertama/.test(first) && /2\.\s*Butir kedua/.test(first));
  checkThat('isi tabel terbawa', first.includes('Alpha') && first.includes('Beta'));
  checkThat('field PAGE di footer bernilai per halaman', /Halaman 1/.test(first) && /Halaman 2/.test(second));
  checkThat('font bermetrik identik yang dipakai: Arial, Times, Calibri', ['LiberationSans-Regular.ttf', 'LiberationSerif-Regular.ttf', 'Carlito-Regular.ttf'].every((file) => loaded.includes(file)));
  const raw = Buffer.from(pdfBytes).toString('latin1');
  checkThat('gambar ikut tersisip', raw.includes('/Subtype /Image') || raw.includes('/Image'));
  const firstPage = await pdf.getPage(1);
  const content = await firstPage.getTextContent();
  await firstPage.getOperatorList();
  const fontNames = [...new Set(content.items.map((item) => item.fontName))].map((id) => firstPage.commonObjs.get(id)?.name ?? '');
  checkThat('huruf pengganti disematkan ke PDF', fontNames.some((name) => /Liberation/.test(name)), fontNames.join(', '));

  // Floating picture with text wrapping, and a table row taller than a page.
  const { TextWrappingType, TextWrappingSide, HorizontalPositionRelativeFrom, VerticalPositionRelativeFrom } = docx;
  const px = (pt) => (pt * 96) / 72;
  const flowing = new Document({
    sections: [
      {
        properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
        children: [
          new Paragraph({
            children: [
              new ImageRun({
                type: 'png',
                data: png,
                transformation: { width: px(200), height: px(150) },
                floating: {
                  horizontalPosition: { relative: HorizontalPositionRelativeFrom.MARGIN, offset: 0 },
                  verticalPosition: { relative: VerticalPositionRelativeFrom.PARAGRAPH, offset: 0 },
                  wrap: { type: TextWrappingType.SQUARE, side: TextWrappingSide.BOTH_SIDES },
                },
              }),
            ],
          }),
          new Paragraph({ children: [new TextRun({ text: `${body} ${body} ${body}`, font: 'Arial', size: 22 })] }),
          new Table({
            width: { size: 9000, type: WidthType.DXA },
            columnWidths: [9000],
            rows: [
              new TableRow({
                children: [
                  new TableCell({
                    children: Array.from({ length: 90 }, (_, index) => new Paragraph({ children: [new TextRun({ text: `Baris ${index + 1}`, font: 'Arial', size: 22 })] })),
                  }),
                ],
              }),
            ],
          }),
        ],
      },
    ],
  });
  const flowingBytes = await Packer.toBuffer(flowing);
  const flowPdf = await pdfjs.getDocument({
    data: new Uint8Array(
      await convertDocxToPdf(flowingBytes.buffer.slice(flowingBytes.byteOffset, flowingBytes.byteOffset + flowingBytes.byteLength), {
        loadFont: async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url))),
      }),
    ),
  }).promise;
  const flowPage = await flowPdf.getPage(1);
  const height = flowPage.getViewport({ scale: 1 }).height;
  const beside = (await flowPage.getTextContent()).items
    .filter((item) => item.str.trim() && height - item.transform[5] > 72 && height - item.transform[5] < 72 + 150)
    .filter((item) => !/^Baris/.test(item.str));
  checkThat('teks mengalir di samping gambar, tidak menimpanya', beside.length > 0 && beside.every((item) => item.transform[4] >= 72 + 200 - 0.5), beside.slice(0, 4).map((item) => `${item.str.slice(0, 12)}@${item.transform[4].toFixed(1)},${(height - item.transform[5]).toFixed(1)}`).join(' '));
  const rowText = [];
  for (let n = 1; n <= flowPdf.numPages; n++) rowText.push(await (await (await flowPdf.getPage(n)).getTextContent()).items.map((item) => item.str).join(' '));
  const firstRowPage = rowText.findIndex((text) => /Baris 1\b/.test(text));
  const lastRowPage = rowText.findIndex((text) => /Baris 90\b/.test(text));
  checkThat('baris tabel yang tinggi terpecah ke halaman berikutnya', firstRowPage === 0 && lastRowPage > 0, `Baris 1 di hal. ${firstRowPage + 1}, Baris 90 di hal. ${lastRowPage + 1}`);
}

/* =============================== Word -> PDF: sections and page numbers */
console.log('\nWord -> PDF — bagian dan nomor halaman');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const run = (content) => `<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr>${content}</w:r>`;
  const words = (text) => run(`<w:t xml:space="preserve">${text}</w:t>`);
  const BREAK = run('<w:br w:type="page"/>');
  const PAGE = `<w:fldSimple w:instr=" PAGE ">${words('0')}</w:fldSimple>`;
  const p = (content = '', properties = '', section = '') =>
    `<w:p><w:pPr>${properties}<w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/>${section}</w:pPr>${content}</w:p>`;
  const refer = (where, kind, id) => `<w:${where}Reference w:type="${kind}" r:id="${id}"/>`;
  const sect = ({ refs = '', type = '', number = '', title = false, top = 1440, wide = false } = {}) =>
    `<w:sectPr>${refs}${type && `<w:type w:val="${type}"/>`}<w:pgSz ${wide ? 'w:w="16838" w:h="11906" w:orient="landscape"' : 'w:w="11906" w:h="16838"'}/><w:pgMar w:top="${top}" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>${number && `<w:pgNumType ${number}/>`}${title ? '<w:titlePg/>' : ''}</w:sectPr>`;
  /** Paragraphs, then the empty one that ends their section. */
  const ends = (content, options) => content + p('', '', sect(options));
  const lines = (count, name) => Array.from({ length: count }, (_, index) => p(words(`${name}${index}`))).join('');

  /** `parts` are headers (h…) and footers (f…) by relationship id. */
  const pages = async (body, { parts = {}, evenAndOdd = false } = {}) => {
    const kind = (name) => (name.startsWith('f') ? 'footer' : 'header');
    const names = Object.keys(parts);
    const files = {
      '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/>${names.map((name) => `<Override PartName="/word/${name}.xml" ContentType="${MIME}.${kind(name)}+xml"/>`).join('')}</Types>`,
      '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
      'word/document.xml': `<w:document ${W} xmlns:r="${REL}"><w:body>${body}</w:body></w:document>`,
      'word/settings.xml': `<w:settings ${W}>${evenAndOdd ? '<w:evenAndOddHeaders/>' : ''}</w:settings>`,
      'word/_rels/document.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="set" Type="${REL}/settings" Target="settings.xml"/>${names.map((name) => `<Relationship Id="${name}" Type="${REL}/${kind(name)}" Target="${name}.xml"/>`).join('')}</Relationships>`,
    };
    for (const name of names) {
      const tag = kind(name) === 'footer' ? 'ftr' : 'hdr';
      files[`word/${name}.xml`] = `<w:${tag} ${W}>${parts[name]}</w:${tag}>`;
    }
    const docx = zipSync(Object.fromEntries(Object.entries(files).map(([name, xml]) => [name, strToU8(xml)])));
    const bytes = await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), {
      loadFont: async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url))),
    });
    const pdf = await pdfjs.getDocument({ data: bytes, verbosity: 0 }).promise;
    const result = [];
    for (let number = 1; number <= pdf.numPages; number++) {
      const page = await pdf.getPage(number);
      const height = page.view[3];
      const items = (await page.getTextContent()).items
        .filter((item) => item.str?.trim())
        .map((item) => ({ text: item.str.trim(), y: height - item.transform[5] }))
        .sort((a, b) => a.y - b.y);
      const line = (from, to) => items.filter((item) => item.y >= from && item.y < to).map((item) => item.text).join(' ');
      result.push({ top: line(0, 72), body: line(72, 770), bottom: line(770, 842), at: (text) => items.find((item) => item.text === text)?.y });
    }
    return result;
  };
  const h1 = p(words('H ') + PAGE);
  const h2 = p(words('G ') + PAGE);
  const withH1 = { refs: refer('header', 'default', 'h1') };

  // What is expected below is what Word makes of the same documents.
  const inherited = await pages(
    ends(p(words('a')) + p(BREAK) + p(words('b')), { refs: withH1.refs + refer('footer', 'first', 'f1'), title: true, number: 'w:fmt="lowerRoman"' }) +
      ends(p(words('c')) + p(BREAK) + p(words('d')), { title: true, number: 'w:fmt="lowerRoman"' }) +
      ends(p(words('e')), { refs: refer('header', 'default', 'h2') }) +
      p(words('f')) + sect({ title: true }),
    { parts: { h1, h2, f1: p(PAGE) } },
  );
  check(
    'kepala dan kaki halaman diwarisi dari bagian sebelumnya, tiap jenis sendiri-sendiri',
    inherited.map((page) => [page.body, page.top, page.bottom]),
    [['a', '', 'i'], ['b', 'H ii', ''], ['c', '', 'iii'], ['d', 'H iv', ''], ['e', 'G 5', ''], ['f', '', '6']],
  );

  const evens = await pages(lines(80, 'b') + sect({ refs: withH1.refs + refer('header', 'even', 'h2') }), { parts: { h1, h2 }, evenAndOdd: true });
  check('halaman genap memakai kepala halamannya sendiri', evens.map((page) => page.top), ['H 1', 'G 2', 'H 3']);

  const marks = await pages(
    ends(p(words('a')) + p(BREAK)) +
      ends(lines(34, 'b')) +
      p(words('c')) + p('', '<w:pageBreakBefore/>', sect()) +
      ends(p(words('d')) + p(BREAK) + p()) +
      p(words('e')) + sect(),
  );
  check('paragraf kosong penutup bagian tidak membuka halaman sendiri', marks.map((page) => page.body.split(' ')[0]), ['a', 'b0', 'c', 'd', '', 'e']);

  const sides = await pages(
    ends(p(words('a')), withH1) +
      ends(p(words('b')), { type: 'oddPage' }) +
      ends(p(words('c')), { type: 'evenPage' }) +
      ends(p(words('d')), { type: 'evenPage' }) +
      p(words('e')) + sect({ type: 'oddPage', number: 'w:start="1"' }),
    { parts: { h1 } },
  );
  check(
    'bagian yang harus mulai di halaman ganjil atau genap didahului lembar kosong bila perlu',
    sides.map((page) => [page.top, page.body]),
    [['H 1', 'a'], ['', ''], ['H 3', 'b'], ['H 4', 'c'], ['', ''], ['H 6', 'd'], ['H 1', 'e']],
  );

  const joined = await pages(
    ends(p(words('a')), withH1) + p(words('b')) + p(BREAK) + p(words('c')) + sect({ refs: refer('header', 'default', 'h2'), type: 'continuous', number: 'w:start="50"' }),
    { parts: { h1, h2 } },
  );
  check('bagian yang menyambung di tengah halaman: kepala dan nomornya berlaku mulai halaman berikut', joined.map((page) => page.top), ['H 1', 'G 51']);

  const tall = await pages(ends(p(words('a')), withH1) + p(words('b')) + sect({ top: -1440 }), { parts: { h1: lines(5, 'h') } });
  const [pushed, fixed] = [tall[0].at('a'), tall[1]?.at('b')];
  checkThat('kepala halaman yang tinggi mendorong isi, kecuali margin atasnya dikunci', Math.abs(pushed - 151.8) < 1 && Math.abs(fixed - 88.4) < 1, `${pushed} dan ${fixed}`);

  const turned = await pages(
    ends(p(words('a')), withH1) + ends(p(words('b')), { wide: true }) + p(words('c')) + sect(),
    { parts: { h1: p(words('kata panjang sekali untuk kepala halaman ini '.repeat(9))) } },
  );
  const starts = ['a', 'b', 'c'].map((name, index) => turned[index].at(name));
  checkThat('kepala halaman yang diwarisi diukur ulang di halaman melintang', starts[0] - starts[1] > 30 && Math.abs(starts[0] - starts[2]) < 0.1, starts.join(', '));
}

/* ================================ Word -> PDF: list numbers and their indents */
console.log('\nWord -> PDF — nomor subjudul dan daftar');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const ind = (left, hanging) => `<w:ind${left === undefined ? '' : ` w:left="${left}"`}${hanging === undefined ? '' : ` w:hanging="${hanging}"`}/>`;
  const list = (id) => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr>`;
  const style = (id, properties, base = 'Normal') =>
    `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="${base}"/><w:pPr>${properties}</w:pPr></w:style>`;
  const HIDDEN = '<w:rPr><w:vanish/></w:rPr>';
  const p = (text, properties = '', mark = '') =>
    `<w:p><w:pPr>${properties}${mark}</w:pPr>${text ? `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>` : ''}</w:p>`;
  const styled = (text, id, properties = '') => p(text, `<w:pStyle w:val="${id}"/>${properties}`);

  /** Lists 1–9 all set their text at 1000 and the number 400 before it; a style may own one. */
  const typeset = async (body, styles = '', owners = {}) => {
    const ids = [1, 2, 3, 4, 5, 6, 7, 8, 9];
    const files = {
      '[Content_Types].xml': `<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="${MIME}.numbering+xml"/></Types>`,
      '_rels/.rels': `<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
      'word/_rels/document.xml.rels': `<Relationships xmlns="${PACK}/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="n" Type="${REL}/numbering" Target="numbering.xml"/></Relationships>`,
      'word/styles.xml': `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${styles}</w:styles>`,
      'word/numbering.xml': `<w:numbering ${W}>${ids.map((id) => `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>${owners[id] ? `<w:pStyle w:val="${owners[id]}"/>` : ''}<w:lvlText w:val="%1)"/><w:lvlJc w:val="left"/><w:pPr>${ind(1000, 400)}</w:pPr></w:lvl></w:abstractNum>`).join('')}${ids.map((id) => `<w:num w:numId="${id}"><w:abstractNumId w:val="${id}"/></w:num>`).join('')}</w:numbering>`,
      'word/document.xml': `<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1440" w:bottom="1000" w:left="1440" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    };
    const docx = zipSync(Object.fromEntries(Object.entries(files).map(([name, xml]) => [name, strToU8(xml)])));
    const bytes = await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), {
      loadFont: async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url))),
    });
    const page = await (await pdfjs.getDocument({ data: bytes, verbosity: 0 }).promise).getPage(1);
    const lines = new Map();
    for (const item of (await page.getTextContent()).items) {
      if (!item.str?.trim()) continue;
      const y = Math.round(item.transform[5]);
      // Twips from the left margin, as Word files state them.
      lines.set(y, [...(lines.get(y) ?? []), `${item.str.trim()}@${Math.round(item.transform[4] - 72) * 20}`]);
    }
    return [...lines].sort(([a], [b]) => b - a).map(([, items]) => items.join(' '));
  };

  // What is expected below is what Word makes of the same documents.
  const styles =
    style('A', list(1) + ind(700, 300)) +
    style('B', ind(700, 300)) +
    style('BA', list(2), 'B') +
    style('AA', list(3), 'A') +
    style('AB', ind(900), 'A') +
    style('AC', '<w:jc w:val="left"/>', 'A');
  const owners = { 1: 'A', 2: 'BA', 3: 'AA' };
  check(
    'jorokan yang ditulis di gaya bernomor mengalahkan jorokan daftarnya, juga di gaya turunannya',
    await typeset(styled('a', 'A') + styled('b', 'AC') + styled('c', 'AB'), styles, owners),
    ['1)@400 a@700', '2)@400 b@700', '3)@600 c@900'],
  );
  check(
    'gaya yang memasang daftar sendiri memakai jorokan daftar itu, bukan warisan gaya induknya',
    await typeset(styled('a', 'BA') + styled('b', 'AA'), styles, owners),
    ['1)@600 a@1000', '1)@600 b@1000'],
  );
  check(
    'daftar yang dipasang langsung mengalahkan gaya, dan jorokan langsung mengalahkan keduanya',
    await typeset(styled('a', 'A', list(4)) + styled('b', 'A', list(4) + ind(900)) + styled('c', 'A', ind(900)), styles, owners),
    ['1)@600 a@1000', '2)@500 b@900', '1)@600 c@900'],
  );
  check(
    'paragraf yang dikeluarkan dari daftar kembali ke tepi kiri',
    await typeset(styled('a', 'A', list(0)) + styled('b', 'A', list(0) + ind(900)), styles, owners),
    ['a@0', 'b@900'],
  );

  const hidden = await typeset(p('', list(5) + ind(3000), HIDDEN) + p('a', list(6)) + p('', list(6), HIDDEN) + p('b', list(6)));
  check('paragraf kosong tersembunyi tidak menghilangkan nomor subjudul sesudahnya', hidden, ['1)@600 a@1000', '3)@600 b@1000']);
  const joined = await typeset(p('Judul ', list(7), HIDDEN) + p('lanjutannya'));
  checkThat('judul yang disambung teks di baris yang sama tetap bernomor', joined.length === 1 && joined[0].startsWith('1)@600 Judul') && joined[0].includes('lanjutannya'), joined.join(' | '));
}

/* ============================ Word -> PDF: bibliographies and text from web pages */
console.log('\nWord -> PDF — daftar pustaka dan teks dari halaman web');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const JUSTIFIED = '<w:jc w:val="both"/>';
  const RIGHT = '<w:jc w:val="right"/>';
  /** A web page box: its id, its margins, and the boxes inside it. */
  const div = (id, left, right, inner = '', top = 0, bottom = 0) =>
    `<w:div w:id="${id}"><w:marLeft w:val="${left}"/><w:marRight w:val="${right}"/><w:marTop w:val="${top}"/><w:marBottom w:val="${bottom}"/>${inner && `<w:divsChild>${inner}</w:divsChild>`}</w:div>`;
  const p = (text, id, properties = '') =>
    `<w:p><w:pPr>${properties}<w:divId w:val="${id}"/></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

  /** Lines of the first page: text, and both ends in twips from the left margin. The right margin is at 9000. */
  const typeset = async (body, divs = '') => {
    const files = {
      '[Content_Types].xml': `<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/>${divs && `<Override PartName="/word/webSettings.xml" ContentType="${MIME}.webSettings+xml"/>`}</Types>`,
      '_rels/.rels': `<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
      'word/_rels/document.xml.rels': `<Relationships xmlns="${PACK}/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/>${divs && `<Relationship Id="w" Type="${REL}/webSettings" Target="webSettings.xml"/>`}</Relationships>`,
      'word/styles.xml': `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
      'word/document.xml': `<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1466" w:bottom="1000" w:left="1440" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    };
    if (divs) files['word/webSettings.xml'] = `<w:webSettings ${W}><w:divs>${divs}</w:divs></w:webSettings>`;
    const docx = zipSync(Object.fromEntries(Object.entries(files).map(([name, xml]) => [name, strToU8(xml)])));
    const bytes = await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), {
      loadFont: async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url))),
    });
    const page = await (await pdfjs.getDocument({ data: bytes, verbosity: 0 }).promise).getPage(1);
    const lines = new Map();
    for (const item of (await page.getTextContent()).items) {
      if (!item.str?.trim()) continue;
      const y = Math.round(item.transform[5]);
      const line = lines.get(y) ?? { text: '', y, left: Infinity, right: -Infinity };
      const start = item.transform[4] - 72;
      line.text += item.str;
      line.left = Math.min(line.left, Math.round(start) * 20);
      line.right = Math.max(line.right, Math.round(start + item.width) * 20);
      lines.set(y, line);
    }
    return [...lines].sort(([a], [b]) => b - a).map(([, line]) => line);
  };
  const starts = (lines) => lines.map((line) => `${line.text.trim()}@${line.left}`);
  const LONG =
    'Nugroho, A., Wibowo, S., dan Lestari, D. (2021). Pengelolaan air minum berbasis masyarakat di kawasan perdesaan: ' +
    'pelajaran dari lima kabupaten di Pulau Jawa. Jurnal Teknik Lingkungan dan Permukiman, 14(2), 101–118. ' +
    'Diterbitkan oleh Himpunan Ahli Teknik Penyehatan dan Lingkungan bersama Pusat Penelitian Permukiman, Bandung.';

  // What is expected below is what Word makes of the same documents.
  // Mendeley puts the whole list in a box with a left margin, and each entry in a box of its own.
  const [first, ...entry] = await typeset(
    p('Entri pendek', 11) + p(LONG, 12, JUSTIFIED),
    div(10, 480, 0, div(11, 0, 0) + div(12, 0, 0)),
  );
  check(
    'daftar pustaka Mendeley: semua baris menjorok sebesar margin kotaknya, tepi kanannya tetap',
    [first.left, entry.length > 2, entry.map((line) => line.left), entry.slice(0, -1).map((line) => line.right)],
    [480, true, entry.map(() => 480), entry.slice(1).map(() => 9000)],
  );

  const boxes = div(20, 300, 400, div(21, 500, 600)) + div(22, 200, 0);
  check(
    'margin kotak yang bersarang dijumlahkan, kotak di sebelahnya tidak ikut',
    starts(await typeset(p('a', 20) + p('b', 21) + p('c', 22), boxes)),
    ['a@300', 'b@800', 'c@200'],
  );

  const [outer, inner, ...narrow] = await typeset(p('a', 20, RIGHT) + p('b', 21, RIGHT) + p(LONG, 21, JUSTIFIED), boxes);
  check(
    'margin kanan kotak menyempitkan baris',
    [outer.right, inner.right, narrow.length > 2, narrow.slice(0, -1).map((line) => [line.left, line.right])],
    [8600, 8000, true, narrow.slice(1).map(() => [800, 8000])],
  );

  const [own, end, ...hanging] = await typeset(
    p('a', 30, '<w:ind w:left="600"/>') + p('b', 30, `<w:ind w:right="200"/>${RIGHT}`) + p(LONG, 30, '<w:ind w:hanging="480"/>'),
    div(30, 480, 400),
  );
  check(
    'margin kotak ditambahkan pada jorokan paragrafnya sendiri, juga yang menggantung',
    [own.left, end.right, hanging.length > 2, hanging.map((line) => line.left)],
    [1080, 8400, true, hanging.map((_, index) => (index ? 480 : 0))],
  );

  const exact = '<w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="exact"/>';
  const own400 = '<w:spacing w:before="400" w:after="400" w:line="300" w:lineRule="exact"/>';
  const stack = await typeset(
    p('a', 99, exact) + p('b', 50, exact) + p('c', 50, exact) + p('d', 99, exact) + p('e', 50, own400) + p('f', 99, exact) + p('g', 61, exact) + p('h', 62, exact) + p('i', 60, exact) + p('j', 99, exact),
    div(50, 480, 0, '', 200, 300) + div(60, 480, 0, div(61, 0, 0, '', 100, 160) + div(62, 0, 0, '', 100, 160), 200, 300),
  );
  check(
    'jarak atas dan bawah kotak: hanya di tepinya, dan yang terbesar yang berlaku',
    stack.slice(1).map((line, index) => stack[index].y - line.y - 15),
    [10, 0, 15, 20, 20, 10, 8, 8, 15],
  );

  const stray = p('a', 99) + p('b', 99, '<w:ind w:left="600"/>');
  check('kotak yang tidak terdaftar diabaikan', starts(await typeset(stray + p('c', 40), div(40, 480, 0))), ['a@0', 'b@600', 'c@480']);
  check('dokumen tanpa webSettings.xml tetap terbaca, teksnya di tepi kiri', starts(await typeset(stray)), ['a@0', 'b@600']);
}

/* ============================================== Word -> PDF: tables and Aptos */
console.log('\nWord -> PDF — tabel dan huruf Aptos');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const p = (text, properties = '', run = '') => `<w:p><w:pPr>${properties}</w:pPr><w:r><w:rPr>${run}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const borders = (size, sides) => `<w:tblBorders>${sides.split(' ').map((side) => `<w:${side} w:val="single" w:sz="${size}" w:space="0" w:color="auto"/>`).join('')}</w:tblBorders>`;
  const ALL = 'top left bottom right insideH insideV';
  /** Rows of cells given as paragraphs. `widths` are the cells' own where cell spacing sets them apart from the grid. */
  const table = (rows, grid, properties, { spacing = 0, widths = grid, jc = '' } = {}) =>
    `<w:tbl><w:tblPr><w:tblW w:w="${grid.reduce((sum, width) => sum + width, 0)}" w:type="dxa"/>${jc && `<w:jc w:val="${jc}"/>`}${spacing ? `<w:tblCellSpacing w:w="${spacing}" w:type="dxa"/>` : ''}${properties}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${grid.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${rows
      .map((cells) => `<w:tr>${cells.map((cell, index) => `<w:tc><w:tcPr><w:tcW w:w="${widths[index]}" w:type="dxa"/></w:tcPr>${cell}</w:tc>`).join('')}</w:tr>`)
      .join('')}</w:tbl>`;
  const TABLE_NORMAL =
    '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>';

  /** Lines are 15 pt high; every piece of text comes back with its position, points from the page's top left. */
  const typeset = async (body, { mode = 15, tableStyle = TABLE_NORMAL } = {}) => {
    const files = {
      '[Content_Types].xml': `<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/></Types>`,
      '_rels/.rels': `<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
      'word/_rels/document.xml.rels': `<Relationships xmlns="${PACK}/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/></Relationships>`,
      'word/styles.xml': `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="300" w:lineRule="exact"/></w:pPr></w:style><w:style w:type="paragraph" w:customStyle="1" w:styleId="Lain"><w:name w:val="Lain"/><w:basedOn w:val="Normal"/></w:style>${tableStyle}</w:styles>`,
      'word/settings.xml': `<w:settings ${W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`,
      'word/document.xml': `<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1440" w:bottom="1000" w:left="1440" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    };
    const docx = zipSync(Object.fromEntries(Object.entries(files).map(([name, xml]) => [name, strToU8(xml)])));
    const bytes = await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), {
      loadFont: async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url))),
    });
    const page = await (await pdfjs.getDocument({ data: bytes, verbosity: 0 }).promise).getPage(1);
    return (await page.getTextContent()).items
      .filter((item) => item.str?.trim())
      .map((item) => ({ text: item.str.trim(), x: item.transform[4], y: 841.9 - item.transform[5], right: item.transform[4] + item.width }));
  };
  const near = (values, expected, slack = 0.4) => values.length === expected.length && values.every((value, index) => Math.abs(value - expected[index]) <= slack);
  const show = (values) => values.map((value) => value.toFixed(1)).join(', ');
  /** Distances from each line to the next. */
  const steps = (items) => {
    const lines = [...new Set(items.map((item) => Math.round(item.y * 10) / 10))].sort((a, b) => a - b);
    return lines.slice(1).map((y, index) => y - lines[index]);
  };
  const starts = (items) => items.map((item) => item.x);

  // The numbers below are Word's, from its PDF of the same documents.
  const close = '<w:spacing w:after="200"/><w:contextualSpacing/>';
  const other = '<w:pStyle w:val="Lain"/>';
  const context = steps(
    await typeset(
      p('awal') +
        table([[p('a', close), p('b')], [p('c'), p('d')]], [3000, 3000], borders(4, ALL)) + p('antara') +
        table([[p('e', close), p('f', other)], [p('g'), p('h')]], [3000, 3000], borders(4, ALL)) + p('antara') +
        table([[p('i'), p('j', close)], [p('k', other), p('l')]], [3000, 3000], borders(4, ALL)) + p('akhir'),
    ),
  );
  checkThat('jarak antarparagraf segaya di dalam tabel dibuang, dibandingkan dengan sel berikutnya', near(context, [15.5, 15.5, 15.5, 15.5, 25.5, 15.5, 15.5, 15.5, 15.5]), show(context));

  const spaced = await typeset(
    p('awal') + table([[p('a'), p('b')], [p('c'), p('d')]], [2036, 2964], borders(24, ALL), { spacing: 60, widths: [1856, 2784] }) + p('akhir'),
  );
  checkThat('tabel berjarak antarsel: garis dan jarak tepinya mengambil tempat di kiri', near(starts(spaced).slice(1, 5), [87.9, 187, 87.9, 187]), show(starts(spaced)));
  checkThat('tabel berjarak antarsel: tinggi barisnya', near(steps(spaced), [27, 27, 27]), show(steps(spaced)));
  const framed = steps(await typeset(p('awal') + table([[p('a')], [p('b')], [p('c')]], [3000], borders(8, 'top left bottom right'), { spacing: 60, widths: [2640] }) + p('akhir')));
  checkThat('sel terluar tabel berjarak memakai garis luar tabelnya', near(framed, [23, 21, 21, 23]), show(framed));

  const plain = p('awal') + table([[p('a'), p('b')]], [2000, 3000], '') + p('antara') + table([[p('c'), p('d')]], [2000, 3000], '', { jc: 'right' });
  const cells = (items) => starts(items.filter((item) => item.text.length === 1));
  const modern = cells(await typeset(plain));
  checkThat('tabel di dokumen Word 2013 ke atas: garis tabelnya di margin', near(modern, [77.4, 177.4, 278.7, 378.7]), show(modern));
  const legacy = cells(await typeset(plain, { mode: 14 }));
  checkThat('tabel di dokumen mode lama: teksnya yang di margin', near(legacy, [72, 172, 284.1, 384.1]), show(legacy));
  const bare = cells(await typeset(plain, { tableStyle: '' }));
  checkThat('tanpa gaya tabel bawaan, sel tidak punya margin', near(bare, [72.3, 172.3, 273.6, 373.6], 0.8), show(bare));

  const APTOS = '<w:rFonts w:ascii="Aptos" w:hAnsi="Aptos"/><w:sz w:val="24"/>';
  const auto = '<w:spacing w:line="240" w:lineRule="auto"/>';
  const aptos = await typeset(p('Rekapitulasi penduduk kecamatan', auto, APTOS) + p('Tebal: Kabupaten 2025', auto, `${APTOS.replace('<w:sz', '<w:b/><w:sz')}`) + p('akhir', auto, APTOS));
  const ends = aptos.filter((item, index) => aptos[index + 1]?.y !== item.y).map((item) => item.right);
  checkThat('huruf Aptos memakai lebar dan tinggi baris aslinya', near(ends, [251.7, 195.7, 97.7], 0.6) && near(steps(aptos), [14.65, 14.65], 0.2), `${show(ends)} / ${show(steps(aptos))}`);
}

/* ======================================== Word and PowerPoint -> PDF: flowcharts */
console.log('\nWord dan PowerPoint -> PDF — diagram alir');
{
  const { zipSync, unzipSync, strToU8, strFromU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const PptxGenJS = (await import('pptxgenjs')).default;
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');
  const { convertPptxToPdf } = await import('../lib/office/pptx-to-pdf/index.ts');

  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const NS =
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
  const emu = (points) => Math.round(points * 12700);
  const line = (width, extra = '') => `<a:ln w="${emu(width)}"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>${extra}</a:ln>`;
  const TAIL = '<a:tailEnd type="triangle"/>';
  const preset = (name, adjust = {}) => `<a:prstGeom prst="${name}"><a:avLst>${Object.entries(adjust).map(([key, value]) => `<a:gd name="${key}" fmla="val ${value}"/>`).join('')}</a:avLst></a:prstGeom>`;
  const properties = ({ x = 0, y = 0, w, h, flip = '', geometry, ln }) => `<a:xfrm ${flip}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>${geometry}${ln}`;
  const p = (content, spacing = '') => `<w:p><w:pPr>${spacing}</w:pPr>${content}</w:p>`;
  const r = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const br = '<w:r><w:br/></w:r>';

  let id = 1;
  /** A shape floating at x, y points from the page's top left. */
  const shape = ({ x, y, w, h, text = '', body = '', ...rest }) =>
    `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${++id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${emu(x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${emu(y)}</wp:posOffset></wp:positionV><wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="b${id}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>${text ? '<wps:cNvSpPr/>' : '<wps:cNvCnPr/>'}<wps:spPr>${properties({ w, h, ...rest })}</wps:spPr>${text && `<wps:txbx><w:txbxContent>${text}</w:txbxContent></wps:txbx>`}<wps:bodyPr ${body}/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>`;

  /** Text and outlines of a page: x, y from its top left; dashes as set. */
  const read = async (bytes) => {
    const page = await (await pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise).getPage(1);
    const height = page.view[3];
    const texts = (await page.getTextContent()).items.filter((item) => item.str?.trim()).map((item) => ({ text: item.str.trim(), x: item.transform[4], y: height - item.transform[5] }));
    const { fnArray, argsArray } = await page.getOperatorList();
    const multiply = (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
    let state = { matrix: [1, 0, 0, 1, 0, 0], dash: [] };
    const saved = [];
    const paths = [];
    let clips = 0;
    fnArray.forEach((fn, index) => {
      const args = argsArray[index];
      if (fn === pdfjs.OPS.save) saved.push(state);
      else if (fn === pdfjs.OPS.restore) state = saved.pop() ?? state;
      else if (fn === pdfjs.OPS.transform) state = { ...state, matrix: multiply(state.matrix, args) };
      else if (fn === pdfjs.OPS.setDash) state = { ...state, dash: [...args[0]] };
      else if (fn === pdfjs.OPS.clip) clips++;
      else if (fn === pdfjs.OPS.constructPath && args[0] !== pdfjs.OPS.endPath && args[1]?.[0]) {
        const data = args[1][0];
        const points = [];
        // Codes: 0 move, 1 line, 2 curve, 3 quadratic, 4 close.
        for (let at = 0; at < data.length; ) {
          const count = [1, 1, 3, 2, 0][data[at++]];
          for (let k = 0; k < count; k++, at += 2) {
            const m = state.matrix;
            points.push([m[0] * data[at] + m[2] * data[at + 1] + m[4], height - (m[1] * data[at] + m[3] * data[at + 1] + m[5])]);
          }
        }
        paths.push({ points, dash: state.dash, filled: args[0] === pdfjs.OPS.fill });
      }
    });
    return { texts, paths, clips };
  };

  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
  const typeset = async (body) => {
    const files = {
      '[Content_Types].xml': `<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/></Types>`,
      '_rels/.rels': `<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
      'word/_rels/document.xml.rels': `<Relationships xmlns="${PACK}/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
      'word/styles.xml': `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
      'word/document.xml': `<w:document ${NS}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1440" w:bottom="1000" w:left="1440" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    };
    const docx = zipSync(Object.fromEntries(Object.entries(files).map(([name, xml]) => [name, strToU8(xml)])));
    return read(await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), { loadFont }));
  };
  const near = (points, expected, slack = 0.15) => points?.length === expected.length && points.every((point, index) => point.every((value, axis) => Math.abs(value - expected[index][axis]) <= slack));
  const show = (points) => (points ?? []).map((point) => point.map((value) => value.toFixed(1)).join(',')).join(' ');
  const checkPoints = (label, points, expected, slack) => checkThat(label, near(points, expected, slack), show(points));
  const at = (items) => items.map((item) => [item.x, item.y]);

  // The numbers below are Word's and PowerPoint's own, from their PDFs of the same files.
  const lines = (await typeset(p(r('a')) + p(r('b') + br) + p(r('c')) + p(br) + p(r('d')) + p(r('e') + br + br) + p(r('f')))).texts;
  const steps = lines.slice(1).map((item, index) => Math.round((item.y - lines[index].y) / 11.5));
  check('pemisah baris di akhir paragraf membuka satu baris kosong', steps, [1, 2, 3, 1, 3]);

  // The connectors of a real flowchart: bent beyond their ends, one mirrored.
  const elbows = [
    { x: 60, y: 60, w: 80, h: 50, geometry: preset('bentConnector3', { adj1: 135000 }), ln: line(1.5, TAIL) },
    { x: 200, y: 60, w: 4, h: 80, flip: 'flipH="1"', geometry: preset('bentConnector3', { adj1: -600000 }), ln: line(1.5, TAIL) },
    { x: 300, y: 60, w: 80, h: 50, flip: 'rot="5400000"', geometry: preset('bentConnector3', { adj1: 30000 }), ln: line(1.5, TAIL) },
    { x: 420, y: 60, w: 80, h: 50, geometry: preset('curvedConnector2'), ln: line(1.5, TAIL) },
  ];
  const ends = [
    { x: 60, y: 200, w: 100, h: 0, geometry: preset('line'), ln: line(0.5, TAIL) },
    { x: 60, y: 220, w: 100, h: 0, geometry: preset('line'), ln: line(6, TAIL) },
    { x: 60, y: 250, w: 100, h: 0, geometry: preset('line'), ln: line(3, '<a:tailEnd type="oval"/>') },
    { x: 200, y: 200, w: 100, h: 0, geometry: preset('line'), ln: line(3, '<a:prstDash val="lgDash"/>') },
  ];
  const checkLines = (app, { paths }) => {
    const [bent, bentHead, mirrored, mirroredHead, turned, turnedHead, , curvedHead, , thin, , thick, , dot, dashed] = paths;
    checkPoints(`${app}: garis siku berbelok di luar ujungnya`, bent?.points, [[60, 60], [168, 60], [168, 110], [145, 110]]);
    checkPoints(`${app}: panahnya searah ruas terakhir`, bentHead?.points, [[140, 110], [146, 107], [146, 113]]);
    checkPoints(`${app}: garis siku yang dicerminkan`, mirrored?.points, [[204, 60], [228, 60], [228, 140], [205, 140]]);
    checkPoints(`${app}: panah garis yang dicerminkan`, mirroredHead?.points, [[200, 140], [206, 143], [206, 137]]);
    checkPoints(`${app}: garis siku yang diputar`, turned?.points, [[365, 45], [365, 69], [315, 69], [315, 120]]);
    checkPoints(`${app}: panah garis yang diputar`, turnedHead?.points, [[315, 125], [312, 119], [318, 119]]);
    checkPoints(`${app}: panah garis lengkung mengikuti lengkungnya`, curvedHead?.points, [[500, 110], [496.3, 104.4], [502.2, 103.7]]);
    checkPoints(`${app}: panah garis tipis tidak ikut mengecil`, thin?.points, [[160, 200], [154, 203], [154, 197]]);
    checkPoints(`${app}: panah garis tebal ikut membesar`, thick?.points, [[160, 220], [142, 229], [142, 211]]);
    const across = (dot?.points ?? []).map(([x]) => x);
    checkPoints(`${app}: bulatan berpusat di ujung garis`, [[Math.min(...across), Math.max(...across)]], [[155.5, 164.5]]);
    check(`${app}: garis putus-putus`, dashed?.dash, [24, 9]);
  };
  checkLines('Word', await typeset(p([...elbows, ...ends].map(shape).join(''))));

  const boxes = [
    ['diamond', {}], ['parallelogram', { adj: 50000 }], ['flowChartPredefinedProcess', {}], ['flowChartInputOutput', {}],
    ['downArrow', {}], ['hexagon', {}], ['flowChartMagneticDisk', {}], ['flowChartManualInput', {}],
  ].map(([name, adjust], index) => ({ x: 60 + (index % 4) * 120, y: 60 + Math.floor(index / 4) * 90, w: 100, h: 60, geometry: preset(name, adjust), ln: line(1) }));
  const insides = [[25, 15], [20.8, 12.5], [12.5, 0], [20, 0], [25, 0], [13.3, 8], [0, 20], [0, 12]];
  const word = await typeset(p(boxes.map((box) => shape({ ...box, text: p(r('Aa')) })).join('')));
  // Word keeps the text off half the line's width too; PowerPoint does not.
  const first = 3.6 + 9.4;
  const expected = (edge, baseline) => boxes.map((box, index) => [box.x + insides[index][0] + 7.2 + edge, box.y + insides[index][1] + baseline + edge]);
  checkPoints('Word: teks di dalam bentuk diagram alir', at(word.texts), expected(0.5, first), 0.35);
  check('Word: garis dalam bentuk proses terdefinisi ikut digambar', word.paths.filter(({ points }) => points.length === 2 && Math.abs(points[0][0] - points[1][0]) < 0.01).map(({ points }) => Math.round(points[0][0] * 2) / 2), [312.5, 387.5]);

  const freeform = '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100" h="50"><a:moveTo><a:pt x="0" y="25"/></a:moveTo><a:lnTo><a:pt x="50" y="0"/></a:lnTo><a:lnTo><a:pt x="100" y="50"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>';
  const drawn = await typeset(p(shape({ x: 60, y: 60, w: 120, h: 60, geometry: freeform, ln: line(1) }) + shape({ x: 60, y: 200, w: 40, h: 20, geometry: freeform.replace('x="50"', 'x="hc"'), ln: line(1) })));
  checkPoints('Word: bentuk bebas digambar menurut titiknya', drawn.paths[0]?.points, [[60, 90], [120, 60], [180, 120]]);
  check('Word: bentuk bebas yang titiknya berupa rumus menjadi kotak, tanpa galat', drawn.paths[1]?.points.length, 4);

  const rect = { y: 60, w: 60, h: 60, geometry: preset('rect'), ln: line(1) };
  const after = (points) => `<w:spacing w:after="${points * 20}"/>`;
  const tall = p(r('satu') + br + r('dua') + br + r('tiga'));
  const anchored = await typeset(
    p(
      shape({ ...rect, x: 60, body: 'anchor="ctr"', text: p(r('A')) }) +
        shape({ ...rect, x: 140, body: 'anchor="ctr"', text: p(r('B'), after(20)) }) +
        shape({ ...rect, x: 220, body: 'anchor="b"', text: p(r('C'), after(20)) }) +
        shape({ ...rect, x: 300, h: 30, body: 'anchor="ctr"', text: tall }),
    ),
  );
  checkPoints('Word: jarak setelah paragraf terakhir ikut dihitung saat teks ditengahkan', at(anchored.texts.slice(0, 3)), [[67.7, 93.6], [147.7, 83.6], [227.7, 93.8]], 0.3);
  checkPoints('Word: teks yang lebih tinggi dari kotaknya dimulai dari atas', at(anchored.texts.slice(3)), [[307.7, 73.5], [307.7, 85], [307.7, 96.5]], 0.3);
  check('Word: dan dipotong di batas dalam kotaknya', [anchored.clips, word.clips], [3, 0]);

  /** The same shapes on a slide. */
  const present = async (items) => {
    const deck = new PptxGenJS();
    deck.defineLayout({ name: 'A4', width: 595.3 / 72, height: 841.9 / 72 });
    deck.layout = 'A4';
    deck.addSlide();
    const files = unzipSync(new Uint8Array(await deck.write({ outputType: 'nodebuffer' })));
    const xml = items.map((item, index) => {
      const text = item.text ? `<p:txBody><a:bodyPr wrap="square" anchor="t"/><a:lstStyle/><a:p><a:pPr algn="l"/><a:r><a:rPr lang="en-US" sz="1000"><a:latin typeface="Arial"/></a:rPr><a:t>${item.text}</a:t></a:r></a:p></p:txBody>` : '';
      return `<p:sp><p:nvSpPr><p:cNvPr id="${index + 10}" name="b${index}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${properties(item)}</p:spPr>${text}</p:sp>`;
    });
    files['ppt/slides/slide1.xml'] = strToU8(strFromU8(files['ppt/slides/slide1.xml']).replace('</p:spTree>', `${xml.join('')}</p:spTree>`));
    const pptx = zipSync(files);
    return read(await convertPptxToPdf(pptx.buffer.slice(pptx.byteOffset, pptx.byteOffset + pptx.byteLength), { loadFont }));
  };
  const slide = await present([...elbows, ...ends]);
  checkLines('PowerPoint', { paths: slide.paths.slice(-15) });
  checkPoints('PowerPoint: teks di dalam bentuk diagram alir', at((await present(boxes.map((box) => ({ ...box, text: 'Aa' })))).texts), expected(0, first + 0.33), 0.35);
}

/* ============================ Word and PowerPoint -> PDF: turned shapes and their text */
console.log('\nWord dan PowerPoint -> PDF — bentuk yang diputar');
{
  const { zipSync, unzipSync, strToU8, strFromU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const PptxGenJS = (await import('pptxgenjs')).default;
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');
  const { convertPptxToPdf } = await import('../lib/office/pptx-to-pdf/index.ts');

  const org = 'http://schemas.openxmlformats.org';
  const rel = `${org}/officeDocument/2006/relationships`;
  const part = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const xmlns =
    Object.entries({ w: 'wordprocessingml/2006/main', wp: 'drawingml/2006/wordprocessingDrawing', a: 'drawingml/2006/main', pic: 'drawingml/2006/picture', r: 'officeDocument/2006/relationships', mc: 'markup-compatibility/2006' })
      .map(([prefix, path]) => `xmlns:${prefix}="${org}/${path}"`)
      .join(' ') + ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"';
  const emu = (points) => Math.round(points * 12700);
  const dot = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64'));

  const words = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const p = (content, before = 0) => `<w:p><w:pPr><w:spacing w:before="${before * 20}" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${content}</w:p>`;
  const xfrm = (x, y, w, h, { rot = 0, flip = '' }, inner = '') => `<a:xfrm rot="${rot * 60000}" ${flip}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/>${inner}</a:xfrm>`;
  const paint = '<a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>';
  const edges = 'wrap="square" lIns="127000" tIns="63500" rIns="254000" bIns="190500"';
  const preset = (name = 'rect') => `<a:prstGeom prst="${name}"><a:avLst/></a:prstGeom>`;
  const two = p(words('Satu')) + p(words('dua'));

  /** Drawings: a shape with text, a picture, a group — each at x, y within what holds it. */
  const box = (x, y, w, h, { text = two, body = '', geometry, ...turn } = {}) =>
    `<wps:wsp><wps:cNvSpPr/><wps:spPr>${xfrm(x, y, w, h, turn)}${preset(geometry)}${paint}</wps:spPr><wps:txbx><w:txbxContent>${text}</w:txbxContent></wps:txbx><wps:bodyPr ${edges} ${body}><a:noAutofit/></wps:bodyPr></wps:wsp>`;
  const photo = (w, h, turn) => `<pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="g"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="g"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>${xfrm(0, 0, w, h, turn)}${preset()}</pic:spPr></pic:pic>`;
  const group = (w, h, inner, { of = [w, h], ...turn } = {}) =>
    `<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr>${xfrm(0, 0, w, h, turn, `<a:chOff x="0" y="0"/><a:chExt cx="${emu(of[0])}" cy="${emu(of[1])}"/>`)}</wpg:grpSpPr>${inner}</wpg:wgp>`;
  const graphic = (inner) => {
    const kind = inner.startsWith('<wps') ? 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape' : inner.startsWith('<wpg') ? 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup' : `${org}/drawingml/2006/picture`;
    return `<a:graphic><a:graphicData uri="${kind}">${inner}</a:graphicData></a:graphic>`;
  };
  let id = 1;
  const drawing = (content) => `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>${content}</w:drawing></mc:Choice></mc:AlternateContent></w:r>`;
  const offset = (axis, from, points) => `<wp:position${axis} relativeFrom="${from}"><wp:posOffset>${emu(points)}</wp:posOffset></wp:position${axis}>`;
  const effect = (sides = [0, 0, 0, 0]) => `<wp:effectExtent ${['l', 't', 'r', 'b'].map((side, index) => `${side}="${emu(sides[index])}"`).join(' ')}/>`;
  const floating = (w, h, inner, { across = offset('H', 'page', 200), down = offset('V', 'page', 200), wrap = '<wp:wrapNone/>', sides } = {}) =>
    drawing(`<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${++id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${across}${down}<wp:extent cx="${emu(w)}" cy="${emu(h)}"/>${effect(sides)}${wrap}<wp:docPr id="${id}" name="s${id}"/>${graphic(inner)}</wp:anchor>`);
  const inline = (w, h, inner, sides) => drawing(`<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${emu(w)}" cy="${emu(h)}"/>${effect(sides)}<wp:docPr id="${++id}" name="i${id}"/>${graphic(inner)}</wp:inline>`);
  const alone = (turn, w = 160, h = 60) => p(floating(w, h, box(0, 0, w, h, turn)));
  const members = box(10, 20, 80, 40, { text: p(words('Satu')) }) + box(100, 60, 80, 40, { text: p(words('Dua')), rot: 90 });
  const besideIt = { across: offset('H', 'margin', 60), down: offset('V', 'paragraph', 60), wrap: '<wp:wrapSquare wrapText="right"/>' };
  const over = { across: offset('H', 'margin', 0), down: offset('V', 'paragraph', 0), wrap: '<wp:wrapTopAndBottom/>' };

  const pages = {
    'diputar 90': alone({ rot: 90 }),
    'diputar 30': alone({ rot: 30 }),
    'dibalik tegak': alone({ flip: 'flipV="1"', geometry: 'rtTriangle', text: p(words('Satu')) }, 160, 120),
    'dibalik datar': alone({ flip: 'flipH="1"', geometry: 'rtTriangle', text: p(words('Satu')) }, 160, 120),
    'teks turun': alone({ body: 'vert="vert"' }),
    'teks naik': alone({ body: 'vert="vert270" anchor="ctr"' }),
    'teks tegak lurus': alone({ rot: 90, body: 'upright="1"' }),
    'badan teks 180': alone({ body: 'rot="10800000"' }),
    'grup 90': p(floating(200, 120, group(200, 120, members, { rot: 90 }))),
    'grup dibalik': p(floating(200, 120, group(200, 120, members, { flip: 'flipH="1"' }))),
    'grup diregang': p(floating(300, 60, group(300, 60, members, { of: [200, 120] }))),
    'gambar 90': p(floating(100, 50, photo(100, 50, { rot: 90 }))),
    'gambar dibalik': p(floating(100, 50, photo(100, 50, { rot: 30, flip: 'flipH="1"' }))),
    'rata kanan': p(floating(160, 60, box(0, 0, 160, 60, { rot: 90 }), { across: '<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>', sides: [5, 6, 7, 8] })),
    'dibungkus teks': p(floating(160, 60, box(0, 0, 160, 60, { rot: 90 }), besideIt) + words('kata '.repeat(150))),
    'di dalam baris': p(words('a') + inline(160, 60, box(0, 0, 160, 60, { rot: 90 }), [5, 6, 7, 8]) + words('b')) + p(words('sesudah')),
    'di atas teksnya': p(words('awal')) + p(floating(200, 100, box(0, 0, 200, 100), over) + words('isi'), 12) + p(words('sesudah')),
    'di atas teks sel': `${p(words('awal'))}<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="8000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="8000" w:type="dxa"/></w:tcPr>${p(floating(200, 100, box(0, 0, 200, 100), { ...over, across: offset('H', 'column', 0) }) + words('isi'), 12)}</w:tc></w:tr></w:tbl>${p(words('sesudah'))}`,
  };
  const docx = zipSync({
    '[Content_Types].xml': strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${org}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="${part}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${part}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${part}.settings+xml"/></Types>`),
    '_rels/.rels': strToU8(`<Relationships xmlns="${org}/package/2006/relationships"><Relationship Id="d" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${org}/package/2006/relationships"><Relationship Id="s" Type="${rel}/styles" Target="styles.xml"/><Relationship Id="t" Type="${rel}/settings" Target="settings.xml"/><Relationship Id="g" Type="${rel}/image" Target="g.png"/></Relationships>`),
    'word/styles.xml': strToU8(`<w:styles ${xmlns}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults></w:styles>`),
    'word/settings.xml': strToU8(`<w:settings ${xmlns}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
    'word/g.png': dot,
    'word/document.xml': strToU8(`<w:document ${xmlns}><w:body>${Object.values(pages).map((body, index) => (index === 0 ? body : body.replace('<w:pPr>', '<w:pPr><w:pageBreakBefore/>'))).join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`),
  });

  // The same in PowerPoint, which turns a few things about other points.
  const line = (text) => `<a:p><a:r><a:rPr lang="id-ID" sz="1200"><a:latin typeface="Times New Roman"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`;
  const onSlide = (x, y, w, h, { text = line('Satu') + line('dua'), body = '', geometry, ...turn } = {}) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${++id}" name="s${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, y, w, h, turn)}${preset(geometry)}${paint}</p:spPr><p:txBody><a:bodyPr ${edges} ${body}><a:noAutofit/></a:bodyPr><a:lstStyle/>${text}</p:txBody></p:sp>`;
  const slideGroup = (w, h, inner, { of = [w, h], ...turn } = {}) =>
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${++id}" name="g${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrm(200, 200, w, h, turn, `<a:chOff x="0" y="0"/><a:chExt cx="${emu(of[0])}" cy="${emu(of[1])}"/>`)}</p:grpSpPr>${inner}</p:grpSp>`;
  const onSlides = onSlide(10, 20, 80, 40, { text: line('Satu') }) + onSlide(100, 60, 80, 40, { text: line('Dua'), rot: 90 });
  const slides = {
    'diputar 90': onSlide(200, 200, 160, 60, { rot: 90 }),
    'teks turun': onSlide(200, 200, 160, 60, { body: 'vert="vert"' }),
    'teks naik, diputar 90': onSlide(200, 200, 160, 60, { rot: 90, body: 'vert="vert270"' }),
    'teks tegak lurus': onSlide(200, 200, 160, 60, { rot: 90, body: 'upright="1"' }),
    'badan teks 180': onSlide(200, 200, 160, 60, { body: 'rot="10800000"' }),
    'dibalik tegak': onSlide(200, 200, 160, 120, { flip: 'flipV="1"', geometry: 'rtTriangle', text: line('Satu') }),
    'grup 90': slideGroup(200, 120, onSlides, { rot: 90 }),
    'grup diregang': slideGroup(300, 60, onSlides, { of: [200, 120] }),
  };
  const blank = new PptxGenJS();
  blank.layout = 'LAYOUT_WIDE';
  for (let count = 0; count < Object.keys(slides).length; count++) blank.addSlide();
  const files = unzipSync(new Uint8Array(await blank.write({ outputType: 'nodebuffer' })));
  Object.values(slides).forEach((body, index) => {
    const name = `ppt/slides/slide${index + 1}.xml`;
    files[name] = strToU8(strFromU8(files[name]).replace('</p:spTree>', `${body}</p:spTree>`));
  });
  const pptx = zipSync(files);

  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
  /** Each page's words, with where they start and the angle they run at, and the planes its pictures fill. */
  const read = async (bytes, names) => {
    const pdf = await pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise;
    const out = {};
    for (const [index, name] of names.entries()) {
      const page = await pdf.getPage(index + 1);
      const height = page.view[3];
      const texts = (await page.getTextContent()).items
        .filter((item) => item.str.trim())
        .map(({ str, transform: [a, b, , , x, y] }) => [str.trim(), x, height - y, (Math.round((-Math.atan2(b, a) * 180) / Math.PI) + 360) % 360]);
      const { fnArray, argsArray } = await page.getOperatorList();
      const multiply = (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
      let matrix = [1, 0, 0, 1, 0, 0];
      const saved = [];
      const pictures = [];
      fnArray.forEach((fn, at) => {
        if (fn === pdfjs.OPS.save) saved.push(matrix);
        else if (fn === pdfjs.OPS.restore) matrix = saved.pop() ?? matrix;
        else if (fn === pdfjs.OPS.transform) matrix = multiply(matrix, argsArray[at]);
        else if (fn === pdfjs.OPS.paintImageXObject) pictures.push(matrix);
      });
      out[name] = { texts, pictures };
    }
    return out;
  };
  const near = (value, target) => Math.abs(value - target) <= 0.35;
  /** Whether the named words stand where Office puts them: { word: [x, y, angle] }. */
  const stands = (page, expected) => Object.entries(expected).every(([word, [x, y, angle]]) => page?.texts.some(([text, ...at]) => text === word && near(at[0], x) && near(at[1], y) && at[2] === angle));
  const shown = (page) => JSON.stringify(page && { texts: page.texts.slice(0, 6), pictures: page.pictures });
  const fills = (page, matrix) => page?.pictures.length === 1 && matrix.every((value, index) => near(page.pictures[0][index], value));

  // Where the words stand is Office's own, read from its PDF export of these
  // very files. Tilted text Word exports as a picture: there the picture's
  // plane gives the place and the angle.
  const inWord = await read(await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), { loadFont }), Object.keys(pages));
  const word = (label, expected) => {
    const wrong = Object.entries(expected).filter(([name, at]) => !stands(inWord[name], at));
    checkThat(label, wrong.length === 0, wrong.map(([name]) => `${name}: ${shown(inWord[name])}`).join(' | '));
  };
  word('Word: teks ikut berputar bersama bentuknya', { 'diputar 90': { Satu: [293.5, 160.4, 90], dua: [279.7, 160.4, 90] }, 'diputar 30': { Satu: [226.5, 183.7, 30] } });
  word('Word: bentuk yang dibalik memutar atau menggeser teksnya, tidak mencerminkannya', { 'dibalik tegak': { Satu: [336.3, 293.4, 180] }, 'dibalik datar': { Satu: [277.3, 286.7, 0] } });
  word('Word: teks menurun dan menaik, barisnya sedikit lebih renggang', { 'teks turun': { Satu: [328.1, 205.6, 90], dua: [314, 205.6, 90] }, 'teks naik': { Satu: [272.3, 244.6, 270], dua: [286.5, 244.6, 270] } });
  word('Word: teks yang diminta tetap tegak dan teks dengan putaran sendiri', { 'teks tegak lurus': { Satu: [255.5, 171.6, 0], dua: [255.5, 185.4, 0] }, 'badan teks 180': { Satu: [339.7, 233.5, 180] } });
  word('Word: anggota grup ikut diputar, dibalik, dan diregang', {
    'grup 90': { Satu: [323.4, 180.5, 90], Dua: [309.5, 303.4, 180] },
    'grup dibalik': { Satu: [320.6, 236.7, 0], Dua: [256.8, 309.6, 270] },
    'grup diregang': { D: [423.5, 230.6, 90] },
  });
  checkThat(
    'Word: gambar diputar dan dibalik',
    fills(inWord['gambar 90'], [0, -100, 50, 0, 225, 666.9]) && fills(inWord['gambar dibalik'], [-86.6, 50, 25, 43.3, 280.8, 570.3]),
    shown(inWord['gambar 90']) + shown(inWord['gambar dibalik']),
  );
  word('Word: bentuk yang rebah memakai tempat kotaknya yang sudah berputar', { 'rata kanan': { Satu: [499.9, 160.3, 90] }, 'di dalam baris': { Satu: [125.8, 88.4, 90], sesudah: [72, 259.8, 0] } });
  const beside = inWord['dibungkus teks'].texts.filter(([text]) => text.startsWith('kata'));
  checkThat('Word: teks membungkus bentuk yang rebah sejak baris pertamanya', beside.length > 0 && beside.slice(0, 12).every(([, x]) => near(x, 242.1)), shown(inWord['dibungkus teks']));
  word('Word: teks tidak menimpa objek yang bergantung di paragrafnya sendiri', { 'di atas teksnya': { isi: [72, 208.9, 0], sesudah: [72, 222.7, 0], Satu: [82.6, 102.5, 0] } });
  word('Word: begitu pula di dalam sel tabel', { 'di atas teks sel': { sesudah: [72, 222.7, 0] } });

  const inPowerPoint = await read(await convertPptxToPdf(pptx.buffer.slice(pptx.byteOffset, pptx.byteOffset + pptx.byteLength), { loadFont }), Object.keys(slides));
  const slide = (label, expected) => {
    const wrong = Object.entries(expected).filter(([name, at]) => !stands(inPowerPoint[name], at));
    checkThat(label, wrong.length === 0, wrong.map(([name]) => `${name}: ${shown(inPowerPoint[name])}`).join(' | '));
  };
  slide('PowerPoint: teks ikut berputar dan terbalik bersama bentuknya', { 'diputar 90': { Satu: [293.4, 160, 90], dua: [279, 160, 90] }, 'dibalik tegak': { Satu: [283.4, 233.4, 180] } });
  slide('PowerPoint: arah teks, teks tetap tegak, dan putaran teks sendiri', {
    'teks turun': { Satu: [328.4, 205.1, 90], dua: [314, 205.1, 90] },
    'teks naik, diputar 90': { Satu: [265, 171.7, 0] },
    'teks tegak lurus': { Satu: [260, 166.7, 0] },
    'badan teks 180': { Satu: [350, 243.4, 180] },
  });
  slide('PowerPoint: anggota grup ikut diputar dan diregang', { 'grup 90': { Satu: [323.4, 180.1, 90], Dua: [310, 303.4, 180] }, 'grup diregang': { Satu: [225, 226.7, 0], D: [423.4, 230.1, 90] } });
}

/* ====================================== Word and PowerPoint -> PDF: Cambria and kerning */
console.log('\nWord dan PowerPoint -> PDF — huruf Cambria dan kerning');
{
  const { zipSync, unzipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const PptxGenJS = (await import('pptxgenjs')).default;
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');
  const { convertPptxToPdf } = await import('../lib/office/pptx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const type = (font, size, more = '') => `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/>${more}<w:sz w:val="${size * 2}"/></w:rPr>`;
  /** A paragraph in one font; `runs` are its pieces of text, set alike. */
  const p = (runs, font, size, more = '') =>
    `<w:p><w:pPr>${type(font, size)}</w:pPr>${[runs].flat().map((text) => `<w:r>${type(font, size, more)}<w:t xml:space="preserve">${text}</w:t></w:r>`).join('')}</w:p>`;
  const LONG = 'Jumlah penduduk Kabupaten Wonosobo menurut hasil registrasi tahun 2025 bertambah 1.234 jiwa (0,8%) dibandingkan tahun sebelumnya.';
  const TIGHT = 'AVATAR To. Ya, VAKSIN Tabel-Ya';
  const KERN = '<w:kern w:val="28"/>';
  const body = [
    ...['', '<w:b/>', '<w:i/>', '<w:b/><w:i/>'].map((style) => p(LONG, 'Cambria', 12, style)),
    p(['Laporan Tahunan T', 'abel A', 'vatar'], 'Cambria', 26, `<w:spacing w:val="5"/>${KERN}`),
    p(TIGHT, 'Cambria', 12, KERN),
    p(TIGHT, 'Cambria', 12, '<w:kern w:val="2"/>'),
    p(TIGHT, 'Times New Roman', 12, '<w:kern w:val="2"/>'),
    p(TIGHT, 'Calibri', 12, '<w:kern w:val="2"/>'),
    p('renggang', 'Cambria', 12, '<w:spacing w:val="60"/>'),
    p('Teks Cambria Math tebal', 'Cambria Math', 12, '<w:b/>'),
    p('αβγ ΣΩ Кириллица ₁₂', 'Cambria', 12),
    p('akhir', 'Cambria', 12),
  ].join('');
  const docx = zipSync({
    '[Content_Types].xml': strToU8(`<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/></Types>`),
    '_rels/.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/></Relationships>`),
    'word/styles.xml': strToU8(`<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`),
    'word/settings.xml': strToU8(`<w:settings ${W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
    'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`),
  });

  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
  /** The first page's lines: [baseline from the top, where the text ends]. */
  const linesOf = async (bytes) => {
    const page = await (await pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise).getPage(1);
    const lines = [];
    for (const { str, transform, width } of (await page.getTextContent()).items) {
      if (!str.trim()) continue;
      const y = page.view[3] - transform[5];
      const line = lines.find((other) => Math.abs(other[0] - y) < 0.6);
      if (line) line[1] = Math.max(line[1], transform[4] + width);
      else lines.push([y, transform[4] + width]);
    }
    return lines.sort((a, b) => a[0] - b[0]);
  };
  const show = (lines) => lines.map((line) => line.map((value) => value.toFixed(1)).join(' ')).join(' | ');
  const same = (lines, expected, slack) => lines.length === expected.length && lines.every((line, at) => line.every((value, index) => Math.abs(value - expected[at][index]) <= slack));

  // Baselines and line ends are Word's own, from its PDF of this very file.
  const lines = await linesOf(await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), { loadFont }));
  const word = (label, from, expected) => checkThat(label, same(lines.slice(from, from + expected.length), expected, 0.5), show(lines.slice(from, from + expected.length)));
  word('Cambria biasa, tebal, miring: lebar huruf, pemenggalan, dan tinggi baris', 0, [[83.4, 465.9], [97.5, 395.1], [111.5, 496.8], [125.7, 421.1], [139.7, 513.4], [153.7, 329.5], [167.8, 487.5], [181.9, 415]]);
  word('judul gaya Title: kerning, juga antarpotongan teks, dan jarak huruf', 8, [[209.3, 417.1]]);
  word('kerning baru dipakai sejak ukuran yang diminta', 9, [[226.5, 243.6], [240.5, 234.3]]);
  word('kerning Times New Roman dan Calibri', 11, [[254.3, 245.9], [268.4, 223.2]]);
  word('jarak antarhuruf ikut digambar', 13, [[283, 140.7]]);
  word('Cambria Math sebagai teks biasa: tebalnya selebar yang biasa', 14, [[297.2, 199.6]]);
  word('Cambria: huruf Yunani, Kiril, dan indeks', 15, [[311.2, 185.9], [325.3, 99]]);

  // Caladea draws it. Only the release of 2013 is as wide as Cambria: the one
  // on Google Fonts, put in its place by mistake, would be stretched instead.
  const fontkit = (await import('@pdf-lib/fontkit')).default;
  const { CAMBRIA } = await import('../lib/office/docx-to-pdf/metrics.ts');
  const off = [];
  for (const [style, file] of [['regular', 'Regular'], ['bold', 'Bold'], ['italic', 'Italic'], ['boldItalic', 'BoldItalic']]) {
    const font = fontkit.create(await loadFont(`Caladea-${file}.ttf`));
    const widths = new Map(CAMBRIA[style].widths.split(' ').map((pair) => pair.split(':').map((value) => parseInt(value, 36))));
    for (const character of 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789 .,;:()-–“”éç') {
      const code = character.codePointAt(0);
      if (Math.abs(font.glyphForCodePoint(code).advanceWidth / font.unitsPerEm - widths.get(code) / 2048) > 0.001) off.push(style + ' ' + character);
    }
  }
  checkThat('Caladea selebar Cambria, huruf demi huruf, di keempat gaya', off.length === 0, off.join(', '));

  /** What each font draws, over a whole PDF: { Caladea-Bold: 'text', … } */
  const drawnBy = async (bytes) => {
    const pdf = await pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise;
    const out = {};
    for (let number = 1; number <= pdf.numPages; number++) {
      const page = await pdf.getPage(number);
      await page.getOperatorList();
      for (const { str, fontName } of (await page.getTextContent()).items) {
        const name = page.commonObjs.get(fontName).name.replace(/^[A-Z]{6}\+/, '').replace(/-\d+$/, '');
        out[name] = (out[name] ?? '') + str;
      }
    }
    return out;
  };
  const files = unzipSync(docx);
  const wordPdf = (content) => {
    const packed = zipSync({ ...files, 'word/document.xml': strToU8(`<w:document ${W} xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>${content}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`) });
    return convertDocxToPdf(packed.buffer.slice(packed.byteOffset, packed.byteOffset + packed.byteLength), { loadFont });
  };
  const styled = await drawnBy(await wordPdf(['', '<w:b/>', '<w:i/>', '<w:b/><w:i/>'].map((style) => p('Judul', 'Cambria', 12, style)).join('')));
  checkThat('Cambria digambar dengan Caladea, di keempat gaya', ['Regular', 'Bold', 'Italic', 'BoldItalic'].every((style) => styled[`Caladea-${style}`]?.trim() === 'Judul'), JSON.stringify(styled));

  const mixed = await drawnBy(await wordPdf(p('Kadar αβ Кир → x≤5 • ⁿ', 'Cambria', 12)));
  const letters = (text) => (text ?? '').replace(/\s/g, '');
  checkThat('huruf Yunani, Kiril, dan panah yang tidak dimiliki Caladea digambar Liberation Serif', letters(mixed['Caladea-Regular']) === 'Kadarx≤5' && letters(mixed.LiberationSerif ?? mixed['LiberationSerif-Regular']) === 'αβКир→•ⁿ', JSON.stringify(mixed));

  const formula = (text) => `<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/></w:rPr><m:t>${text}</m:t></m:r>`;
  const equation = await drawnBy(await wordPdf(`<w:p><m:oMath>${formula('abσ=2')}</m:oMath></w:p>`));
  checkThat('huruf rumus memakai Caladea, huruf Yunaninya Liberation Serif', letters(equation['Caladea-Italic']) === 'ab' && letters(equation['Caladea-Regular']) === '=2' && letters(equation['LiberationSerif-Italic']) === 'σ', JSON.stringify(equation));

  // A word whose letters come from two fonts still ends where Word ends it.
  const split = await linesOf(await wordPdf(p('αβγ ΣΩ Кириллица', 'Cambria', 12) + p('abcαβγdef', 'Cambria', 12, '<w:spacing w:val="40"/>')));
  checkThat('potongan dua huruf berbeda tersambung tanpa celah', split.length === 2 && same(split, [[83.4, 173.6], [97.5, 141.6]], 0.3), show(split));

  const deck = new PptxGenJS();
  deck.defineLayout({ name: 'uji', width: 10, height: 7.5 });
  deck.layout = 'uji';
  deck.addSlide().addText('Jumlah penduduk Kabupaten Wonosobo, menurut hasil registrasi tahun 2025, bertambah 1.234 jiwa (0,8%) – AVATAR To. Ya, VAKSIN di setiap kecamatan.', { x: 0.5, y: 0.5, w: 9, h: 3, fontFace: 'Cambria', fontSize: 28, valign: 'top', margin: 0 });
  const pptx = await deck.write({ outputType: 'nodebuffer' });
  const ends = (await linesOf(await convertPptxToPdf(pptx.buffer.slice(pptx.byteOffset, pptx.byteOffset + pptx.byteLength), { loadFont }))).map(([, end]) => end);
  // PowerPoint's own line ends.
  checkThat('PowerPoint: Cambria dengan kerning, baris berakhir di tempat yang sama', ends.length === 3 && [632.6, 628, 667.7].every((end, index) => Math.abs(end - ends[index]) <= 0.6), show([ends]));
}

/* ====================================== Word and PowerPoint -> PDF: hyphens */
console.log('\nWord dan PowerPoint -> PDF — tanda hubung');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const PptxGenJS = (await import('pptxgenjs')).default;
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');
  const { convertPptxToPdf } = await import('../lib/office/pptx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
  const wordPdf = (body) => {
    const docx = zipSync({
      '[Content_Types].xml': strToU8(`<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/></Types>`),
      '_rels/.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
      'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/></Relationships>`),
      'word/settings.xml': strToU8(`<w:settings ${W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
      'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1440" w:bottom="1000" w:left="1440" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    });
    return convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), { loadFont });
  };
  /** Each page's lines, top down: { text, end }. */
  const linesOf = async (bytes) => {
    const pdf = await pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise;
    const pages = [];
    for (let number = 1; number <= pdf.numPages; number++) {
      const lines = [];
      const { items } = await (await pdf.getPage(number)).getTextContent();
      for (const { str, transform, width } of items) {
        if (!str) continue;
        const line = lines.find((other) => Math.abs(other.y - transform[5]) < 0.6);
        if (line) [line.text, line.end] = [line.text + str, Math.max(line.end, transform[4] + width)];
        else lines.push({ y: transform[5], text: str, end: transform[4] + width });
      }
      pages.push(lines.map((line) => ({ ...line, text: line.text.trim() })));
    }
    return pages;
  };

  const text = (value) => `<w:t xml:space="preserve">${value}</w:t>`;
  const run = (inner, font = 'Arial') => `<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:sz w:val="24"/></w:rPr>${inner}</w:r>`;
  const p = (inner) => `<w:p><w:pPr><w:spacing w:after="0"/><w:ind w:right="6900"/></w:pPr>${inner}</w:p>`;
  const MARK = '<w:p><w:r><w:t>#</w:t></w:r></w:p>';
  // Where Word 2019 ends the lines, whether the hyphen shares its run or not.
  const kinds = [
    ['tanda hubung biasa', text('-'), 'kata satu lima-/enambelas'],
    ['tanda hubung tak putus (Ctrl+Shift+-) tidak memutus baris', '<w:noBreakHyphen/>', 'kata satu/lima-enambelas'],
    ['U+2011 digambar sebagai tanda hubung, tidak memutus baris', text('\u2011'), 'kata satu/lima-enambelas'],
    ['U+2010 digambar sebagai tanda hubung, boleh memutus baris', text('\u2010'), 'kata satu lima-/enambelas'],
    ['U+00AD yang diketik selalu tampak, tidak memutus baris', text('\u00ad'), 'kata satu/lima-enambelas'],
    ['tanda hubung opsional (Ctrl+-) tampak di ujung baris', '<w:softHyphen/>', 'kata satu lima-/enambelas'],
    ['U+2012 boleh memutus baris', text('\u2012'), 'kata satu lima\u2012/enambelas'],
    ['U+2015 tidak memutus baris', text('\u2015'), 'kata satu/lima\u2015enambelas'],
  ];
  const body = kinds.map(([, sign]) => p(run(text('kata satu lima') + sign + text('enambelas'))) + MARK + p(run(text('kata satu lima')) + run(sign) + run(text('enambelas'))) + MARK).join('');
  const broken = (await linesOf(await wordPdf(body))).flat().map((line) => line.text).join('/').split('/#').map((part) => part.replace(/^\//, ''));
  kinds.forEach(([label, , expected], index) => check(`Word: ${label}`, broken.slice(2 * index, 2 * index + 2), [expected, expected]));

  // The same signs in the middle of a line, in fonts that lack some of them.
  const FONTS = ['Arial', 'Times New Roman', 'Calibri', 'Cambria', 'Arial Narrow'];
  const middle = (await linesOf(await wordPdf(FONTS.map((font) => ['-', '\u2010', '\u2011', '\u00ad'].map((sign) => p(run(text(`nn${sign}mm`), font))).join('') + p(run(`${text('nn')}<w:softHyphen/>${text('mm')}`, font))).join('')))).flat();
  const blank = FONTS.filter((font, at) => middle.slice(5 * at, 5 * at + 4).some((line) => line.text !== 'nn-mm' || Math.abs(line.end - middle[5 * at].end) > 0.01));
  check('Word: semua ragam tanda hubung tampak di setiap huruf', blank, []);
  check('Word: tanda hubung opsional di tengah baris tidak tampak', FONTS.map((font, at) => middle[5 * at + 4].text), FONTS.map(() => 'nnmm'));

  // A column is as narrow as its longest unbreakable part: Word's own edges.
  const cell = (width, inner) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p>${inner}</w:p></w:tc>`;
  const narrow = async (sign) => {
    const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/></w:tblPr><w:tblGrid><w:gridCol w:w="600"/><w:gridCol w:w="8000"/></w:tblGrid><w:tr>${cell(600, run(text('abcdefgh') + sign + text('ijklmnop')).replace('"24"', '"22"'))}${cell(8000, run(text('panjang sekali isinya '.repeat(8))).replace('"24"', '"22"'))}</w:tr></w:tbl><w:p/>`;
    return (await linesOf(await wordPdf(table)))[0][0];
  };
  const ends = [];
  for (const sign of [text('-'), '<w:noBreakHyphen/>', '<w:softHyphen/>', text('\u00ad')]) ends.push((await narrow(sign)).end);
  checkThat('Word: kolom tabel cukup lebar untuk kata bertanda hubung tak putus', [506.4, 515.8, 506.4, 515.8].every((end, index) => Math.abs(end - ends[index]) <= 0.4), ends.map((end) => end.toFixed(1)).join(' '));

  const deck = new PptxGenJS();
  deck.defineLayout({ name: 'uji', width: 10, height: 7.5 });
  deck.layout = 'uji';
  const signs = ['-', '\u2011', '\u2010', '\u00ad'];
  for (const sign of signs) {
    const slide = deck.addSlide();
    slide.addText(`kata satu lima${sign}enambelas`, { x: 0.5, y: 0.5, w: 1.9, h: 2, fontFace: 'Arial', fontSize: 18, valign: 'top', margin: 0 });
    slide.addText(`nn${sign}mm`, { x: 5, y: 3, w: 3, h: 1, fontFace: 'Calibri', fontSize: 18, valign: 'top', margin: 0 });
  }
  const pptx = await deck.write({ outputType: 'nodebuffer' });
  const slides = (await linesOf(await convertPptxToPdf(pptx.buffer.slice(pptx.byteOffset, pptx.byteOffset + pptx.byteLength), { loadFont }))).map((lines) => lines.map((line) => line.text).join('/'));
  check('PowerPoint: tanda hubung biasa', slides[0], 'kata satu lima-/enambelas/nn-mm');
  check('PowerPoint: U+2011 dan U+2010 tampak, tidak memutus baris', slides.slice(1, 3), Array(2).fill('kata satu/lima-enambelas/nn-mm'));
  check('PowerPoint: U+00AD hanya tampak di ujung baris', slides[3], 'kata satu lima-/enambelas/nnmm');
}

/* ====================================== Word and PowerPoint -> PDF: signs the font lacks */
console.log('\nWord dan PowerPoint -> PDF — tanda yang tidak dimiliki hurufnya');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const PptxGenJS = (await import('pptxgenjs')).default;
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');
  const { convertPptxToPdf } = await import('../lib/office/pptx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
  const wordPdf = (body) => {
    const docx = zipSync({
      '[Content_Types].xml': strToU8(`<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/></Types>`),
      '_rels/.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
      'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/></Relationships>`),
      'word/styles.xml': strToU8(`<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`),
      'word/settings.xml': strToU8(`<w:settings ${W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
      'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1440" w:bottom="1000" w:left="1440" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    });
    return convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), { loadFont });
  };
  const p = (text, font, line = 240) => `<w:p><w:pPr><w:spacing w:after="0" w:line="${line}" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const textOf = async (bytes) => {
    const pdf = await pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise;
    const pages = [];
    for (let number = 1; number <= pdf.numPages; number++) pages.push((await (await pdf.getPage(number)).getTextContent()).items);
    return pages;
  };
  /** Lines "nn…mm": how far the last letter ends from the first, and the baseline. */
  const measured = (items) => {
    const lines = [];
    for (const { str, transform, width } of items) {
      if (!/nn|mm$/.test(str)) continue;
      let line = lines.find((other) => Math.abs(other.y + transform[5]) < 1.2);
      if (!line) lines.push((line = { y: -transform[5], from: transform[4], to: 0 }));
      line.to = Math.max(line.to, transform[4] + width);
    }
    return lines.map(({ y, from, to }) => ({ y, wide: to - from }));
  };

  // How wide Word 2019 and PowerPoint set each sign, per em.
  const SIGNS = '⇒⇔⇑⟹℃℉✓✗☐☑☒■★►∈➢①₂';
  const WIDTHS = {
    Arial: [0.862, 1.032, 0.582, 1.182, 0.902, 0.882, 0.752, 0.822, 0.862, 0.862, 0.862, 0.6, 0.832, 0.99, 0.622, 0.962, 1.202, 0.412],
    'Times New Roman': [0.872, 1.042, 0.592, 1.182, 1.02, 0.913, 0.752, 0.822, 0.862, 0.862, 0.862, 0.609, 0.832, 0.99, 0.622, 0.962, 1.202, 0.3],
    Calibri: [0.863, 1.033, 0.583, 1.183, 0.903, 0.883, 0.753, 0.823, 0.863, 0.863, 0.863, 0.603, 0.833, 0.993, 0.623, 0.963, 1.33, 0.33],
    Cambria: [0.869, 1.039, 0.589, 1.179, 0.9, 0.878, 0.749, 0.819, 0.859, 0.859, 0.859, 0.849, 0.829, 0.839, 0.62, 0.959, 1.198, 0.407],
    Aptos: [0.87, 1.04, 0.59, 1.18, 0.9, 0.88, 0.75, 0.82, 0.75, 0.75, 0.86, 0.6, 0.83, 0.99, 0.62, 0.96, 0.75, 0.34],
    'Arial Narrow': [0.872, 1.042, 0.592, 1.182, 0.902, 0.882, 0.752, 0.822, 0.862, 0.862, 0.862, 0.6, 0.832, 0.99, 0.622, 0.962, 1.202, 0.412],
    'Courier New': [0.87, 1.04, 0.59, 1.18, 0.9, 0.88, 0.75, 0.82, 0.86, 0.86, 0.86, 0.6, 0.83, 0.6, 0.62, 0.96, 1.2, 0.41],
  };
  const off = (lines, widths) => [...SIGNS].flatMap((sign, at) => {
    const wide = ((lines[at]?.wide ?? 0) - (lines[[...SIGNS].length]?.wide ?? 0)) / 12;
    return Math.abs(wide - widths[at]) <= 0.016 ? [] : [`${sign} ${wide.toFixed(3)} bukan ${widths[at]}`];
  });
  const PAGE = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  const fonts = Object.keys(WIDTHS);
  const all = await textOf(await wordPdf(fonts.map((font) => [...SIGNS, ''].map((sign) => p(`nn${sign}mm`, font)).join('')).join(PAGE)));
  fonts.forEach((font, at) => {
    const wrong = off(measured(all[at]), WIDTHS[font]);
    checkThat(`Word: tanda ⇒ ℃ ✓ ☐ dan lainnya selebar di Word, huruf ${font}`, wrong.length === 0, wrong.join(', '));
  });
  const shown = all[0].map((item) => item.str).join('');
  checkThat('tanda panah tersalin sebagai panah, ℃ sebagai °C', shown.includes('⇒') && shown.includes('⇔') && shown.includes('°C') && shown.includes('°F'), shown);

  // The line grows to the font a sign is borrowed from: Word's own pitches.
  const PITCH = {
    Arial: [[240, [15.48, 14.28, 13.92, 13.92]], [360, [22.32, 22.32, 20.76, 21]]],
    Calibri: [[240, [16.2, 14.64, 14.64, 14.64]], [360, [23.64, 22.56, 21.96, 21.96]]],
    'Courier New': [[240, [16.56, 13.56, 15, 13.56]], [360, [23.28, 21.63, 21.84, 20.64]]],
  };
  for (const [font, cases] of Object.entries(PITCH)) {
    const pages = await textOf(await wordPdf(cases.map(([line]) => ['', ' ✓ ', '', ' ⇒ ', ''].map((sign) => p(`nn${sign}mm`, font, line)).join('')).join(PAGE)));
    const pitches = pages.map((items) => measured(items).map(({ y }, at, lines) => (at ? y - lines[at - 1].y : 0)).slice(1));
    checkThat(`Word: baris bertanda setinggi di Word, spasi 1 dan 1,5, huruf ${font}`, cases.every(([, expected], at) => pitches[at].length === 4 && expected.every((pitch, index) => Math.abs(pitch - pitches[at][index]) <= 0.5)), pitches.map((row) => row.map((pitch) => pitch.toFixed(2)).join(' ')).join(' | '));
  }

  const used = async (body) => {
    const page = await (await pdfjs.getDocument({ data: new Uint8Array(await wordPdf(body)), verbosity: 0 }).promise).getPage(1);
    await page.getOperatorList();
    const { items } = await page.getTextContent();
    return [...new Set(items.filter((item) => item.str.trim()).map((item) => page.commonObjs.get(item.fontName).name.replace(/^.*\+|-\d+$/g, '')))].sort();
  };
  check('huruf tanda hanya ikut bila ada tandanya', [await used(p('Suhu 27 °C', 'Arial')), (await used(p('A ⇒ B', 'Arial'))).includes('Symbol'), (await used(p('A ✓', 'Arial'))).includes('ZapfDingbats')], [['LiberationSans'], true, true]);
  check('penanda emoji (U+FE0F) tidak ikut tergambar', measured((await textOf(await wordPdf(p('nn✔mm', 'Arial') + p('nn✔\ufe0fmm', 'Arial'))))[0]).map(({ wide }, _, [first]) => Math.abs(wide - first.wide) < 0.01), [true, true]);

  const deck = new PptxGenJS();
  deck.defineLayout({ name: 'uji', width: 10, height: 7.5 });
  deck.layout = 'uji';
  for (const font of fonts) deck.addSlide().addText([...SIGNS, ''].map((sign) => ({ text: `nn${sign}mm`, options: { breakLine: true } })), { x: 0.5, y: 0.5, w: 6, h: 6.5, fontFace: font, fontSize: 12, valign: 'top', margin: 0 });
  const pptx = await deck.write({ outputType: 'nodebuffer' });
  const slides = (await textOf(await convertPptxToPdf(pptx.buffer.slice(pptx.byteOffset, pptx.byteOffset + pptx.byteLength), { loadFont }))).map(measured);
  const wrong = fonts.flatMap((font, at) => off(slides[at], WIDTHS[font]).map((text) => `${font}: ${text}`));
  checkThat('PowerPoint: tanda selebar aslinya di tujuh huruf', wrong.length === 0, wrong.join(', '));
  checkThat('PowerPoint: tinggi barisnya tetap', slides.every((lines) => lines.every(({ y }, at) => at === 0 || Math.abs(y - lines[at - 1].y - 14.4) < 0.05)));
}

/* ====================================== Word and PowerPoint -> PDF: symbol fonts */
console.log('\nWord dan PowerPoint -> PDF — huruf Symbol, Wingdings, dan Webdings');
{
  const { zipSync, unzipSync, strToU8, strFromU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const PptxGenJS = (await import('pptxgenjs')).default;
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');
  const { convertPptxToPdf } = await import('../lib/office/pptx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
  const wordPdf = (body) => {
    const docx = zipSync({
      '[Content_Types].xml': strToU8(`<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/></Types>`),
      '_rels/.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
      'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/></Relationships>`),
      'word/styles.xml': strToU8(`<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`),
      'word/settings.xml': strToU8(`<w:settings ${W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
      'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="1440" w:bottom="1000" w:left="1440" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    });
    return convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), { loadFont });
  };
  const look = (font) => `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:sz w:val="24"/></w:rPr>`;
  const run = (font, text) => `<w:r>${look(font)}<w:t xml:space="preserve">${text}</w:t></w:r>`;
  const sym = (font, code) => `<w:r>${look('Arial')}<w:sym w:font="${font}" w:char="F0${code}"/></w:r>`;
  const p = (...runs) => `<w:p><w:pPr><w:spacing w:after="0"/></w:pPr>${runs.join('')}</w:p>`;
  const open = async (bytes) => pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise;
  const itemsOf = async (bytes, number = 1) => (await (await (await open(bytes)).getPage(number)).getTextContent()).items;
  const linesOf = (items) => {
    const lines = [];
    for (const { str, transform, width } of items) {
      if (!str.trim()) continue;
      let line = lines.find((other) => Math.abs(other.y + transform[5]) < 1.2);
      if (!line) lines.push((line = { y: -transform[5], from: transform[4], to: 0, text: '' }));
      line.text += str;
      line.to = Math.max(line.to, transform[4] + width);
    }
    return lines.sort((a, b) => a.y - b.y);
  };
  const plain = (items) => items.map(({ str }) => str).join('').replace(/\s/g, '');

  // Symbol: the same signs whether inserted, typed as letters, or stored in the private area.
  const maths = ['A3', 'B3', 'B9', '61', '62', 'AE', 'DE', 'D6', '22'].map((code) => sym('Symbol', code)).join('');
  check('Word: tanda Symbol tampil sebagai tandanya, bukan bulatan', plain(await itemsOf(await wordPdf(p(maths)))), '≤≥≠αβ→⇒√∀');
  const typed = linesOf(await itemsOf(await wordPdf(p(run('Symbol', 'abc 12')) + p(run('Symbol', '\uf061\uf062\uf063 \uf031\uf032')))));
  check('Word: huruf biasa dalam huruf Symbol menjadi tanda, seperti di Word', typed.map(({ text }) => text.replace(/\s/g, '')), ['αβχ12', 'αβχ12']);

  // Widths and pitches of the Windows fonts, as Word sets them.
  const WIDTHS = {
    Symbol: [['22', 0.713], ['61', 0.631], ['A3', 0.549], ['B3', 0.549], ['AE', 0.987], ['DE', 0.987], ['B7', 0.460], ['D6', 0.549]],
    Wingdings: [['6E', 0.747], ['A8', 0.891], ['FC', 0.786], ['FE', 0.892], ['FD', 0.892], ['D8', 0.794], ['E0', 0.979], ['76', 0.891], ['2C', 1.171]],
    'Wingdings 2': [['50', 0.766], ['52', 0.892], ['97', 0.554], ['A3', 0.891], ['51', 0.892], ['61', 1.000]],
    'Wingdings 3': [['21', 0.891], ['7D', 0.530], ['84', 0.891]],
    Webdings: [['63', 1.000], ['67', 1.000], ['21', 1.000]],
  };
  const off = [];
  for (const [font, widths] of Object.entries(WIDTHS)) {
    const items = await itemsOf(await wordPdf(p(run('Arial', 'nnmm')) + widths.map(([code]) => p(run('Arial', 'nn'), sym(font, code), run('Arial', 'mm'))).join('')));
    // Only the letters at the line's own baseline: signs may be made of raised parts.
    const lines = linesOf(items.filter(({ str }) => /nn|mm$/.test(str)));
    widths.forEach(([code, width], at) => {
      const wide = (lines[at + 1].to - lines[at + 1].from - lines[0].to + lines[0].from) / 12;
      if (Math.abs(wide - width) > 0.005) off.push(`${font} ${code}: ${wide.toFixed(3)} bukan ${width}`);
    });
  }
  checkThat('Word: tanda selebar aslinya di kelima huruf', off.length === 0, off.join(', '));

  const pitches = [];
  for (const [font, pitch] of [['Symbol', 14.7], ['Wingdings', 13.32], ['Wingdings 2', 12.65], ['Wingdings 3', 13.66], ['Webdings', 12]]) {
    const at = (await itemsOf(await wordPdf(p(run(font, '\uf0b7')) + p(run(font, '\uf0b7')) + p(run('Arial', 'x')) + p(run(font, 'c')) + p(run('Arial', 'x'))))).filter(({ str }) => str === 'x').map(({ transform }) => transform[5]);
    if (Math.abs(at[0] - at[1] - 13.8 - pitch) > 0.05) pitches.push(`${font} ${(at[0] - at[1] - 13.8).toFixed(2)} bukan ${pitch}`);
  }
  checkThat('Word: tinggi baris mengikuti huruf simbolnya', pitches.length === 0, pitches.join(', '));

  // What is drawn: a tick in a box, arrows and shapes with no letters of their own.
  const paths = async (body) => {
    const page = await (await open(await wordPdf(body))).getPage(1);
    const { fnArray } = await page.getOperatorList();
    return { drawn: fnArray.filter((op) => op === pdfjs.OPS.constructPath).length, text: plain((await page.getTextContent()).items) };
  };
  const [box, ticked, arrowed, mailbox] = [await paths(p(sym('Wingdings', 'A8'))), await paths(p(sym('Wingdings', 'FE'))), await paths(p(sym('Wingdings', 'E0'))), await paths(p(sym('Wingdings', '2C')))];
  check('Word: kotak, kotak centang, dan panah Wingdings digambar bentuknya', [box, ticked, arrowed], [{ drawn: 1, text: '' }, { drawn: 1, text: '✓' }, { drawn: 2, text: '' }]);
  check('Word: gambar yang tak ada padanannya tetap tampil sebagai bulatan', mailbox, { drawn: 0, text: '•' });

  // PowerPoint stores bullets as the letter that was typed.
  const deck = new PptxGenJS();
  deck.addSlide().addText('BUTIR', { x: 0.5, y: 0.5, w: 6, h: 4, fontFace: 'Calibri', fontSize: 18, bullet: true });
  const zip = unzipSync(await deck.write({ outputType: 'uint8array' }));
  const slide = 'ppt/slides/slide1.xml';
  const bullets = [['Wingdings', 'ü'], ['Wingdings', 'Ø'], ['Wingdings', 'v'], ['Symbol', '·'], ['Wingdings', '•']];
  zip[slide] = strToU8(strFromU8(zip[slide]).replace(/<a:p>.*<\/a:p>/s, bullets.map(([font, char]) => `<a:p><a:pPr marL="342900" indent="-342900"><a:buFont typeface="${font}" charset="2"/><a:buChar char="${char}"/></a:pPr><a:r><a:rPr lang="id-ID" sz="1800"/><a:t>x</a:t></a:r></a:p>`).join('')));
  const pptx = zipSync(zip);
  const shown = plain(await itemsOf(await convertPptxToPdf(pptx.buffer.slice(pptx.byteOffset, pptx.byteOffset + pptx.byteLength), { loadFont }))).replaceAll('x', '');
  check('PowerPoint: butir ü Ø v · • tampil sebagai ✓ ➢ ❖ • ❿', shown, '✓➢❖•❿');
}

/* ====================================== Word and PowerPoint -> PDF: Aptos kerning */
console.log('\nWord dan PowerPoint -> PDF — kerning Aptos');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const PptxGenJS = (await import('pptxgenjs')).default;
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');
  const { convertPptxToPdf } = await import('../lib/office/pptx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const LONG = 'Kenaikan itu tidak merata: Kecamatan Kertek, Watumalang, dan Kejajar tumbuh lebih cepat. Yang terjadi di Tieng, Tambi, dan Parikesit perlu ditinjau ulang oleh Tim Verifikasi.';
  const p = (text, run = '') => `<w:p><w:r><w:rPr>${run}</w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  const font = (name) => `<w:rFonts w:ascii="${name}" w:hAnsi="${name}"/>`;
  const body = [
    p('Laporan Tahunan: Tata Kelola Wilayah Wonosobo', `${font('Aptos Display')}<w:spacing w:val="-10"/><w:kern w:val="28"/><w:sz w:val="56"/>`),
    ...['', '<w:b/>', '<w:i/>', '<w:b/><w:i/>'].map((style) => p(LONG, style)),
    p(LONG, font('Aptos Narrow')),
    p('Tanpa kerning: AVATAR To. Ya, VAKSIN', '<w:kern w:val="0"/>'),
  ].join('');
  // What a new document in today's Word starts from.
  const docx = zipSync({
    '[Content_Types].xml': strToU8(`<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/></Types>`),
    '_rels/.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/></Relationships>`),
    'word/styles.xml': strToU8(`<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr>${font('Aptos')}<w:kern w:val="2"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="278" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`),
    'word/settings.xml': strToU8(`<w:settings ${W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
    'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`),
  });

  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
  /** Each page's lines, top to bottom: [baseline from the top, where the text ends]. */
  const linesOf = async (bytes) => {
    const pdf = await pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise;
    const pages = [];
    for (let number = 1; number <= pdf.numPages; number++) {
      const page = await pdf.getPage(number);
      const lines = [];
      for (const { str, transform, width } of (await page.getTextContent()).items) {
        if (!str.trim()) continue;
        const y = page.view[3] - transform[5];
        const line = lines.find((other) => Math.abs(other[0] - y) < 0.6);
        if (line) line[1] = Math.max(line[1], transform[4] + width);
        else lines.push([y, transform[4] + width]);
      }
      pages.push(lines.sort((a, b) => a[0] - b[0]));
    }
    return pages;
  };
  const show = (lines) => lines.map((line) => line.map((value) => value.toFixed(1)).join(' ')).join(' | ');
  const same = (lines, expected, slack) => lines.length === expected.length && lines.every((line, at) => line.every((value, index) => Math.abs(value - expected[at][index]) <= slack));

  // The numbers are Office's own, from its PDF of the same files.
  const [lines] = await linesOf(await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), { loadFont }));
  const word = (label, from, expected) => checkThat(label, same(lines.slice(from, from + expected.length), expected, 0.5), show(lines.slice(from, from + expected.length)));
  checkThat('dokumen Word baru: jumlah barisnya', lines.length === 15, String(lines.length));
  word('Aptos Display: judul dengan kerning dan jarak huruf', 0, [[98.3, 479.3], [137.9, 191.2]]);
  word('Aptos biasa, tebal, miring, tebal miring', 2, [[170.5, 508.8], [187.5, 519], [212.4, 504.1], [229.3, 518.7], [246.4, 126.3], [271.4, 507], [288.3, 517.1], [313.3, 503.8], [330.3, 518.8], [347.2, 126.2]]);
  word('Aptos Narrow', 12, [[372.2, 506.3], [389.2, 450.9]]);
  word('kerning yang dimatikan tetap mati', 14, [[414.2, 270.1]]);

  const deck = new PptxGenJS();
  deck.defineLayout({ name: 'uji', width: 10, height: 7.5 });
  deck.layout = 'uji';
  const FACES = { Aptos: [640.5, 626.3, 663.6], 'Aptos Display': [655.7, 629, 532.3], 'Aptos Narrow': [648.7, 620.1, 517.7] };
  for (const fontFace of Object.keys(FACES)) {
    deck.addSlide().addText('Jumlah penduduk Kabupaten Wonosobo, menurut hasil registrasi tahun 2025, bertambah 1.234 jiwa (0,8%) – AVATAR To. Ya, VAKSIN di setiap kecamatan.', { x: 0.5, y: 0.5, w: 9, h: 3, fontFace, fontSize: 28, valign: 'top', margin: 0 });
  }
  const pptx = await deck.write({ outputType: 'nodebuffer' });
  const ends = (await linesOf(await convertPptxToPdf(pptx.buffer.slice(pptx.byteOffset, pptx.byteOffset + pptx.byteLength), { loadFont }))).map((page) => page.map(([, end]) => [end]));
  checkThat('PowerPoint: ketiga huruf Aptos berakhir di tempat yang sama', Object.values(FACES).every((expected, index) => same(ends[index], expected.map((end) => [end]), 0.8)), ends.map(show).join(' / '));
}

/* ====================================== Word -> PDF: paragraph borders and shading */
console.log('\nWord -> PDF — garis dan arsiran paragraf');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const box = (sides, size, space, style = 'single') => `<w:pBdr>${sides.split(' ').map((side) => `<w:${side} w:val="${style}" w:sz="${size}" w:space="${space}" w:color="FF0000"/>`).join('')}</w:pBdr>`;
  const ALL = 'top left bottom right';
  const p = (text, { borders = '', shade = '', spacing = '', style = '', drawing = '' } = {}) =>
    `<w:p><w:pPr>${style && `<w:pStyle w:val="${style}"/>`}${borders}${shade && `<w:shd w:val="clear" w:color="auto" w:fill="${shade}"/>`}${spacing && `<w:spacing ${spacing}/>`}</w:pPr>${drawing}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const SPACED = 'w:before="120" w:after="160"';
  /** Fills the page down to `height` points below its top margin. */
  const fill = (height) => p('atas', { spacing: `w:line="${height * 20}" w:lineRule="exact"` });
  const [first, last] = [p('atas'), p('bawah')];
  const photo =
    '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1524000" cy="762000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="foto"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="762000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
  const cases = {
    'garis bawah': first + p('isi', { borders: box('bottom', 8, 4), spacing: SPACED }) + last,
    'kotak tebal': first + p('isi', { borders: box(ALL, 24, 10) }) + last,
    'satu kotak': first + p('isi', { borders: box(ALL, 4, 4), spacing: SPACED }).repeat(3) + last,
    'garis antara': first + p('isi', { borders: box(`${ALL} between`, 8, 4), spacing: SPACED }).repeat(3) + last,
    'garis majemuk': first + p('isi', { borders: box(ALL, 24, 4, 'thinThickSmallGap') }) + last,
    'arsir bersambung': first + p('isi', { spacing: SPACED, shade: 'CCCCCC' }).repeat(2) + last,
    'arsir garis kiri': first + p('isi', { borders: box('left', 24, 4), spacing: SPACED, shade: 'CCCCCC' }) + last,
    'garis gaya dihapus': first + p('isi', { style: 'Kotak', borders: '<w:pBdr><w:top w:val="nil"/></w:pBdr>' }) + last,
    'di samping foto': first + p('pendek', { drawing: photo }) + p('judul', { borders: box('bottom', 8, 4), spacing: SPACED }) + last,
    'tidak muat': fill(677) + p('isi', { borders: box(ALL, 4, 4) }) + last,
    'tidak muat, lanjutan': '',
    terpotong: fill(620) + p('kata '.repeat(150), { borders: box(ALL, 4, 4), spacing: SPACED }) + last,
    'terpotong, lanjutan': '',
  };
  const build = (body, header = '') =>
    zipSync({
      '[Content_Types].xml': strToU8(`<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/><Override PartName="/word/header1.xml" ContentType="${MIME}.header+xml"/></Types>`),
      '_rels/.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
      'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/><Relationship Id="h" Type="${REL}/header" Target="header1.xml"/></Relationships>`),
      'word/styles.xml': strToU8(`<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Kotak"><w:name w:val="Kotak"/><w:basedOn w:val="Normal"/><w:pPr>${box(ALL, 4, 4)}</w:pPr></w:style></w:styles>`),
      'word/settings.xml': strToU8(`<w:settings ${W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
      'word/header1.xml': strToU8(`<w:hdr ${W}>${header || p('')}</w:hdr>`),
      'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}<w:sectPr>${header && '<w:headerReference w:type="default" r:id="h"/>'}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    });
  const pages = Object.values(cases).filter(Boolean);
  const docx = build(pages.map((page, index) => (index === 0 ? page : page.replace('<w:pPr>', '<w:pPr><w:pageBreakBefore/>'))).join(''));
  const letter = build(p('isi surat'), p('INSTANSI').repeat(3) + p('KOP SURAT', { borders: box('bottom', 24, 1, 'thinThickSmallGap') }));

  /** Each page's baselines, and the boxes its red and grey lines and areas fill: [x0, x1, y0, y1]. */
  const read = async (source) => {
    const bytes = await convertDocxToPdf(source.buffer.slice(source.byteOffset, source.byteOffset + source.byteLength), {
      loadFont: async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url))),
    });
    const pdf = await pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise;
    const out = [];
    for (let number = 1; number <= pdf.numPages; number++) {
      const page = await pdf.getPage(number);
      const height = page.view[3];
      const text = [...new Set((await page.getTextContent()).items.filter((item) => item.str.trim()).map((item) => Number((height - item.transform[5]).toFixed(1))))].sort((a, b) => a - b);
      const { fnArray, argsArray } = await page.getOperatorList();
      const multiply = (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
      let state = { matrix: [1, 0, 0, 1, 0, 0], width: 1, fill: '', stroke: '' };
      const saved = [];
      const pieces = [];
      fnArray.forEach((fn, at) => {
        const args = argsArray[at];
        if (fn === pdfjs.OPS.save) saved.push({ ...state });
        else if (fn === pdfjs.OPS.restore) state = saved.pop() ?? state;
        else if (fn === pdfjs.OPS.transform) state.matrix = multiply(state.matrix, args);
        else if (fn === pdfjs.OPS.setLineWidth) state.width = args[0];
        else if (fn === pdfjs.OPS.setFillRGBColor) state.fill = args[0];
        else if (fn === pdfjs.OPS.setStrokeRGBColor) state.stroke = args[0];
        else if (fn === pdfjs.OPS.constructPath && args[2]) {
          const stroked = args[0] === pdfjs.OPS.stroke;
          const color = stroked ? state.stroke : state.fill;
          if (!['#ff0000', '#cccccc'].includes(color)) return;
          const [a, b, c, d, e, f] = state.matrix;
          const [xs, ys] = [[], []];
          for (const [x, y] of [[args[2][0], args[2][1]], [args[2][2], args[2][3]]]) {
            xs.push(a * x + c * y + e);
            ys.push(height - (b * x + d * y + f));
          }
          const piece = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)];
          const half = stroked ? state.width / 2 : 0;
          if (piece[3] - piece[2] < 0.01) (piece[2] -= half), (piece[3] += half);
          else if (piece[1] - piece[0] < 0.01) (piece[0] -= half), (piece[1] += half);
          pieces.push(piece);
        }
      });
      // Sides and shading come paragraph by paragraph: put back together.
      const drawn = [];
      for (const piece of pieces.sort((a, b) => a[2] - b[2])) {
        const above = drawn.find((other) => Math.abs(other[0] - piece[0]) < 0.05 && Math.abs(other[1] - piece[1]) < 0.05 && piece[2] <= other[3] + 0.05);
        if (above) above[3] = Math.max(above[3], piece[3]);
        else drawn.push([...piece]);
      }
      out.push({ text, drawn });
    }
    return out;
  };

  // Word's own, from its PDF of these files. Its corners are pieces of their
  // own, so lines may stop short of them there by the border's width.
  const expected = {
    'garis bawah': { text: [83.2, 103, 129.7], drawn: [[70.6, 524.9, 109.6, 110.5]] },
    'kotak tebal': { text: [83.2, 110.1, 136.8], drawn: [[57.6, 537.8, 85.8, 88.8], [57.6, 60.6, 88.8, 125.7], [534.8, 537.8, 88.8, 125.7], [60.6, 534.8, 122.7, 125.7]] },
    'satu kotak': { text: [83.2, 107.5, 129.3, 151.1, 177.4], drawn: [[66.1, 529.3, 91.9, 92.4], [66.1, 66.6, 92.4, 158.2], [528.8, 529.3, 92.4, 158.2], [66.6, 528.8, 157.7, 158.2]] },
    'garis antara': { text: [83.2, 108, 138.9, 169.6, 196.3], drawn: [[65.7, 529.8, 91.9, 92.9], [65.7, 66.6, 92.9, 177.1], [528.8, 529.8, 92.9, 177.1], [66.6, 528.8, 122.7, 123.6], [66.6, 528.8, 153.4, 154.3], [66.6, 528.8, 176.2, 177.1]] },
    'garis majemuk': { text: [83.2, 105.5, 127.8], drawn: [[62.2, 65.2, 85.9, 116.5], [62.2, 533.3, 85.9, 88.9], [532.5, 533.3, 85.9, 116.5], [65.9, 531.8, 89.7, 90.4], [65.9, 66.6, 90.4, 115.1], [528.8, 531.8, 90.4, 115.1], [66.6, 528.8, 112.1, 115.1], [62.2, 533.3, 115.8, 116.5]] },
    'arsir bersambung': { text: [83.2, 103, 124.8, 146.5], drawn: [[70.6, 524.9, 91.8, 127.3]] },
    'arsir garis kiri': { text: [83.2, 103, 124.8], drawn: [[63.6, 66.6, 91.8, 105.6], [70.6, 524.9, 91.8, 105.6]] },
    'garis gaya dihapus': { text: [83.2, 97, 115.2], drawn: [[66.1, 66.6, 85.8, 104.1], [528.8, 529.3, 85.8, 104.1], [66.6, 528.8, 103.6, 104.1]] },
    'di samping foto': { text: [83.2, 97, 116.8, 143.5], drawn: [[70.6, 395.8, 123.4, 124.3]] },
    'tidak muat': { text: [613.8], drawn: [] },
    'tidak muat, lanjutan': { text: [87.7, 106], drawn: [[66.1, 529.3, 72.1, 72.6], [66.1, 66.6, 72.6, 94.8], [528.8, 529.3, 72.6, 94.8], [66.6, 528.8, 94.3, 94.8]] },
    terpotong: { text: [568.1, 713.7, 727.5, 741.3, 755.1], drawn: [[66.1, 529.3, 698.1, 698.6], [66.1, 66.6, 698.6, 757.8], [528.8, 529.3, 698.6, 757.8]] },
    'terpotong, lanjutan': { text: [83.2, 97, 110.8, 124.6, 150.9], drawn: [[66.1, 66.6, 72, 131.7], [528.8, 529.3, 72, 131.7], [66.6, 528.8, 131.2, 131.7]] },
    kop: { text: [46.6, 60.4, 74.2, 88, 107.3], drawn: [[70.6, 524.9, 91.6, 94.6], [70.6, 524.9, 95.3, 96]] },
  };
  const within = (one, other, corner) => one.every((value, index) => Math.abs(value - other[index]) <= 0.35 + (index < 2 === one[1] - one[0] > one[3] - one[2] ? corner : 0));
  const found = [...(await read(docx)), ...(await read(letter))];
  const matches = (name) => {
    const [page, target] = [found[Object.keys(expected).indexOf(name)], expected[name]];
    const corner = /tebal|majemuk/.test(name) ? 4.6 : 1.1;
    return (
      page !== undefined &&
      page.text.length === target.text.length &&
      page.text.every((y, index) => Math.abs(y - target.text[index]) <= 0.35) &&
      target.drawn.every((line) => page.drawn.some((other) => within(line, other, corner))) &&
      page.drawn.every((line) => target.drawn.some((other) => within(line, other, corner)))
    );
  };
  const check = (label, ...names) => {
    const wrong = names.filter((name) => !matches(name));
    checkThat(label, wrong.length === 0, wrong.map((name) => `${name}: ${JSON.stringify(found[Object.keys(expected).indexOf(name)])}`).join(' | '));
  };
  checkThat('jumlah halamannya', found.length === Object.keys(expected).length, String(found.length));
  check('garis paragraf mengambil tempat: jaraknya dan tebalnya', 'garis bawah', 'kotak tebal');
  check('paragraf berurutan dengan garis yang sama berbagi satu kotak', 'satu kotak');
  check('garis di antara paragraf dalam satu kotak', 'garis antara');
  check('garis majemuk: urutan garisnya dan sudut yang bersarang', 'garis majemuk');
  check('arsiran menyambung antarparagraf, dan berhenti di teks tanpa garis atas-bawah', 'arsir bersambung', 'arsir garis kiri');
  check('garis dari gaya bisa dihapus satu sisi', 'garis gaya dihapus');
  check('di samping objek mengambang, garis berhenti sebelum objeknya', 'di samping foto');
  check('baris terakhir pindah halaman bila garis bawahnya tidak muat', 'tidak muat', 'tidak muat, lanjutan');
  check('kotak yang terpotong halaman tetap terbuka di potongannya', 'terpotong', 'terpotong, lanjutan');
  check('garis kop surat mendorong isi surat', 'kop');
}

/* ====================================== Word -> PDF: superscripts, subscripts, small capitals */
console.log('\nWord -> PDF — pangkat, indeks, dan kapital kecil');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const TIMES = 'Times New Roman';
  const r = (text, size, extra = '', font = TIMES) =>
    `<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/>${extra}<w:sz w:val="${size * 2}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const p = (runs, spacing = '') => `<w:p><w:pPr>${spacing}</w:pPr>${runs}</w:p>`;
  const [UP, DOWN] = ['superscript', 'subscript'].map((value) => `<w:vertAlign w:val="${value}"/>`);
  const SMALL = '<w:smallCaps/>';
  const move = (value) => `<w:position w:val="${value}"/>`;
  const convert = async (body) => {
    const bytes = await convertDocxToPdf(
      zipSync({
        '[Content_Types].xml': strToU8(`<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/></Types>`),
        '_rels/.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
        'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/></Relationships>`),
        'word/styles.xml': strToU8(`<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${TIMES}" w:hAnsi="${TIMES}"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`),
        'word/settings.xml': strToU8(`<w:settings ${W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
        'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`),
      }),
      { loadFont: async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url))) },
    );
    const page = await (await pdfjs.getDocument({ data: (bytes.bytes ?? bytes).slice(), verbosity: 0 }).promise).getPage(1);
    const texts = (await page.getTextContent()).items.filter((item) => item.str.trim()).map((item) => ({ text: item.str.trim(), x: item.transform[4], y: page.view[3] - item.transform[5], size: Math.hypot(item.transform[2], item.transform[3]) }));
    // Underlines and strikes: thin strokes, by the middle of their box.
    const { fnArray, argsArray } = await page.getOperatorList();
    const strokes = fnArray.flatMap((fn, index) => (fn === pdfjs.OPS.constructPath && argsArray[index][2] ? [argsArray[index][2]] : [])).map(([x1, y1, x2, y2]) => ({ x: Math.min(x1, x2), y: page.view[3] - (y1 + y2) / 2 }));
    return { texts, strokes };
  };
  const near = (value, expected, tolerance) => Math.abs(value - expected) <= tolerance;

  // Font, size; then from Word's PDF: the script's size, how far it is raised, how far lowered.
  const scripts = [
    [TIMES, 11, 7, 4, 1],
    [TIMES, 24, 15.5, 8.5, 2],
    ['Arial', 14, 9, 5, 1],
    ['Arial', 36, 23.5, 13, 2.5],
    ['Calibri', 11, 7, 4, 1],
    ['Calibri', 28, 18, 9.5, 2.5],
    ['Cambria', 18, 11.5, 4.5, 1.5],
    ['Cambria', 36, 23.5, 9, 2.5],
    ['Aptos', 12, 7, 4, 1],
    ['Aptos', 28, 17, 10, 2],
    ['Arial Narrow', 24, 15.5, 6, 1.5],
    ['Courier New', 24, 15.5, 6.5, 2.5],
    ['Gill Sans MT', 24, 14.5, 9.5, 3.5],
  ];
  const drawn = await convert(scripts.map(([font, size]) => p(r('Hx', size, '', font) + r('28', size, UP, font) + r('Hx', size, '', font) + r('28', size, DOWN, font))).join(''));
  const wrong = [];
  scripts.forEach(([font, size, small, up, down], index) => {
    const [base, high, , low] = drawn.texts.slice(index * 4, index * 4 + 4);
    const got = [high.size, base.y - high.y, low.size, low.y - base.y];
    if (![small, up, small, down].every((value, at) => near(got[at], value, at % 2 ? 0.51 : 0.05))) wrong.push(`${font} ${size}: ${got.map((value) => value.toFixed(2)).join(' ')}`);
  });
  checkThat('pangkat dan indeks sebesar dan setinggi di Word, di delapan huruf', drawn.texts.length === scripts.length * 4 && wrong.length === 0, wrong.join('; ') || String(drawn.texts.length));

  const tall = await convert(p(r('Hx', 12)) + p(r('2828', 24, UP)) + p(r('Hx', 12)) + p(r('2828', 24, DOWN)) + p(r('Hx', 12)) + p(r('kapital', 24, SMALL)) + p(r('Hx', 12)));
  const steps = tall.texts.filter(({ text }) => text === 'Hx').map(({ y }) => y);
  // Word: 41.4 pt from one 12 pt line to the next over a 24 pt line, whatever is drawn small on it.
  checkThat('baris berisi pangkat, indeks, atau kapital kecil saja setinggi ukuran penuhnya', steps.length === 4 && steps.slice(1).every((y, index) => near(y - steps[index], 41.4, 0.3)), steps.map((y) => y.toFixed(1)).join(' '));

  const small = await convert(p(r('Kapital Kecil 12', 12, SMALL)) + p(r('A-b, c. ß', 20, SMALL)) + p(r('Kapital', 12, SMALL + UP)) + p(r('straße', 14, '<w:caps/>')));
  const shown = small.texts.map(({ text, x, size }) => [text, x, size]);
  // Word's pieces: capitals, figures and signs in full, the rest at 0.8, all to the half point.
  const word = [['K', 72, 12], ['APITAL', 80.7, 9.5], ['K', 116.8, 12], ['ECIL', 125.4, 9.5], ['12', 148.9, 12], ['A-', 72, 20], ['B', 93.3, 16], [',', 103.8, 20], ['C', 112.8, 16], ['.', 123.5, 20], ['ß', 132.5, 16], ['K', 72, 8], ['APITAL', 77.9, 6.5], ['STRAßE', 72, 14]];
  checkThat('kapital kecil hanya mengecilkan huruf kecil; angka, tanda baca, dan ß tetap', shown.length === word.length && word.every(([text, x, size], index) => shown[index][0] === text && near(shown[index][1], x, 0.3) && near(shown[index][2], size, 0.05)), shown.map(([text, x, size]) => `${text}@${x.toFixed(1)}/${size}`).join(' '));

  const moved = await convert(p(r('Hx', 12)) + p(r('Hx', 12) + r('naik', 12, move(12)) + r('Hx', 12) + r('turun', 12, move(-12)) + r('Hx', 12)) + p(r('Hx', 12)) + p(r('Hx', 12) + r('kecil', 12, move(6) + UP) + r('Hx', 12)));
  const at = (text, index = 0) => moved.texts.filter((item) => item.text === text)[index]?.y ?? NaN;
  const places = [at('naik'), at('Hx', 1), at('turun'), at('Hx', 4), at('Hx', 5) - at('kecil')];
  checkThat('teks yang dinaikkan atau diturunkan manual, dan barisnya yang ikut melebar', [97, 103, 109, 122.8, 7.5].every((value, index) => near(places[index], value, 0.51)), places.map((y) => y.toFixed(1)).join(' '));

  const ruled = await convert(p(r('Hx', 12) + r('garis', 12, '<w:strike/>' + UP) + r('Hx', 12) + r('bawah', 12, UP + '<w:u w:val="single"/>')) + p(r('Kecil', 12, SMALL + '<w:u w:val="single"/>')));
  const foot = ruled.texts.find(({ text }) => text === 'Hx').y;
  const under = ruled.texts.find(({ text }) => text === 'K')?.y ?? NaN;
  const heights = ruled.strokes.map(({ y }, index) => (index < 2 ? foot - y : y - under));
  // Word: the underline 3.6 above the baseline, the strike 6.4 above it; one line 1.6 under small capitals.
  checkThat('garis bawah dan coretan ikut naik bersama pangkat, dan lurus di bawah kapital kecil', heights.length === 3 && near(heights[0], 3.6, 0.6) && near(heights[1], 6.4, 0.6) && near(heights[2], 1.6, 0.2), heights.map((y) => y.toFixed(2)).join(' '));
}

/* ====================================== Word -> PDF: underlines and strikes */
console.log('\nWord -> PDF — garis bawah dan coretan');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const TIMES = 'Times New Roman';
  const r = (text, size, extra = '', font = TIMES) =>
    `<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/>${extra}<w:sz w:val="${size * 2}"/></w:rPr>${text === '\t' ? '<w:tab/>' : `<w:t xml:space="preserve">${text}</w:t>`}</w:r>`;
  const p = (runs, props = '') => `<w:p><w:pPr>${props}</w:pPr>${runs}</w:p>`;
  const u = (kind = 'single', color = '') => `<w:u w:val="${kind}"${color && ` w:color="${color}"`}/>`;
  const [STRIKE, DOUBLE, BOLD] = ['<w:strike/>', '<w:dstrike/>', '<w:b/>'];
  const [UP, DOWN] = ['superscript', 'subscript'].map((value) => `<w:vertAlign w:val="${value}"/>`);
  const build = (body, compat = '') =>
    zipSync({
      '[Content_Types].xml': strToU8(`<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/><Override PartName="/word/numbering.xml" ContentType="${MIME}.numbering+xml"/></Types>`),
      '_rels/.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
      'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/><Relationship Id="n" Type="${REL}/numbering" Target="numbering.xml"/></Relationships>`),
      'word/styles.xml': strToU8(`<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${TIMES}" w:hAnsi="${TIMES}"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`),
      'word/settings.xml': strToU8(`<w:settings ${W}><w:compat>${compat}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
      'word/numbering.xml': strToU8(`<w:numbering ${W}>${[u(), ''].map((mark, id) => `<w:abstractNum w:abstractNumId="${id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr>${mark}</w:rPr></w:lvl></w:abstractNum>`).join('')}<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`),
      'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    });
  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));

  /** The strokes of each page: ends, middle below the baseline of the page's first text, thickness, dashes, colour, points. */
  const strokes = async (pages, compat) => {
    const bytes = await convertDocxToPdf(build(pages.map((page, index) => (index ? page.replace('<w:pPr>', '<w:pPr><w:pageBreakBefore/>') : page)).join(''), compat), { loadFont });
    const pdf = await pdfjs.getDocument({ data: (bytes.bytes ?? bytes).slice(), verbosity: 0 }).promise;
    const out = [];
    for (let number = 1; number <= pdf.numPages; number++) {
      const page = await pdf.getPage(number);
      const base = (await page.getTextContent()).items.find((item) => item.str.trim())?.transform[5] ?? 0;
      const { fnArray, argsArray } = await page.getOperatorList();
      let state = { width: 1, dash: [], color: '#000000' };
      const saved = [];
      const found = [];
      fnArray.forEach((fn, index) => {
        const args = argsArray[index];
        if (fn === pdfjs.OPS.save) saved.push({ ...state });
        else if (fn === pdfjs.OPS.restore) state = saved.pop() ?? state;
        else if (fn === pdfjs.OPS.setLineWidth) state.width = args[0];
        else if (fn === pdfjs.OPS.setDash) state.dash = [...args[0]];
        else if (fn === pdfjs.OPS.setStrokeRGBColor) state.color = args[0];
        else if (fn === pdfjs.OPS.constructPath && args[2]) {
          const [x1, y1, x2, y2] = args[2];
          const wavy = Math.abs(y2 - y1) > 0.01;
          // A wave is drawn from the top of the page: its place is told by its height alone.
          found.push({ x1, x2, y: wavy ? NaN : base - (y1 + y2) / 2, h: state.width + Math.abs(y2 - y1), dash: state.dash, color: state.color, wavy });
        }
      });
      out.push(found);
    }
    return out;
  };
  const show = (list) => list.map(({ x1, x2, y, h, color }) => `${x1.toFixed(1)}–${x2.toFixed(1)} y${y.toFixed(2)} t${h.toFixed(2)}${color === '#000000' ? '' : color}`).join(' | ');
  /** Against [from, to, y, thickness, colour] read off Word's PDF. */
  const matches = (got, word) =>
    got.length === word.length &&
    word.every(([x1, x2, y, h, color = '#000000'], index) => Math.abs(got[index].x1 - x1) < 0.4 && Math.abs(got[index].x2 - x2) < 0.4 && Math.abs(got[index].y - y) < 0.25 && Math.abs(got[index].h - h) < 0.2 && got[index].color === color);
  const check = async (label, cases, compat) => {
    const got = await strokes(cases.map(([page]) => page), compat);
    const wrong = cases.flatMap(([, word], index) => (matches(got[index] ?? [], word) ? [] : [`${index + 1}: ${show(got[index] ?? [])}`]));
    checkThat(label, got.length === cases.length && wrong.length === 0, wrong.join('; ') || `${got.length} halaman`);
  };

  // Font, size, style; then the underline's and the strike's middle and thickness.
  const fonts = [
    [TIMES, 12, '', 1.6, 0.6, -2.84, 0.6],
    [TIMES, 36, '', 4.89, 1.8, -8.43, 1.8],
    ['Arial', 12, '', 1.74, 0.84, -2.82, 0.6],
    ['Calibri', 28, '', 4.07, 1.8, -6.01, 1.8],
    ['Cambria', 36, '', 3.23, 2.04, -8.05, 1.8],
    ['Aptos', 36, '', 2.27, 0.84, -11.89, 1.8],
    ['Arial Narrow', 24, '', 3.44, 1.8, -5.62, 1.2],
    ['Courier New', 24, '', 6.08, 0.96, -5.68, 1.2],
    ['Gill Sans MT', 24, '', 2.38, 1.2, -5.66, 1.2],
    ['Calibri', 24, BOLD, 3.54, 1.56, -4.92, 2.16],
  ];
  const drawn = await strokes(fonts.map(([font, size, style]) => p(r('Hxg abc', size, style + u() + STRIKE, font))));
  const off = fonts.flatMap(([font, size, , y, h, strike, strikeH], index) => {
    const [under, across] = drawn[index];
    const good = drawn[index].length === 2 && Math.abs(under.y - y) < 0.2 && Math.abs(under.h - h) < 0.1 && Math.abs(across.y - strike) < 0.2 && Math.abs(across.h - strikeH) < 0.1;
    return good ? [] : [`${font} ${size}: ${show(drawn[index])}`];
  });
  checkThat('garis bawah dan coretan setinggi dan setebal di Word, di delapan huruf', off.length === 0, off.join('; '));

  await check('teks campuran digarisbawahi satu garis, rata-rata menurut lebarnya', [
    [p(r('kecil ', 10, u()) + r('besar ', 20, u()) + r('kecil', 10, u()) + r(' Hx', 12)), [[72, 160.7, 2.04, 0.72]]],
    [p(r('aaaa', 10, u() + '<w:color w:val="FF0000"/>') + r('bbbb', 36, u())), [[72, 89.8, 4.14, 1.56, '#ff0000'], [89.8, 161.8, 4.14, 1.56]]],
    [p(r('satu ', 12, u()) + r('dua ', 12, u(), 'Arial') + r('tiga', 12, BOLD + u())), [[72, 137.2, 1.74, 0.84]]],
    [p(r('hitam ', 12, u()) + r('garis biru', 12, u('single', '0000FF'))), [[72, 102.4, 1.62, 0.6], [102.4, 148, 1.62, 0.6, '#0000ff']]],
  ]);
  await check('coretan mengikuti ukuran tiap teks dan menyambung di spasi', [
    [p(r('kecil ', 10, STRIKE) + r('besar ', 20, STRIKE) + r('kecil', 10, STRIKE)), [[72, 94, -2.28, 0.48], [94, 141.3, -4.68, 0.96], [141.3, 160.7, -2.28, 0.48]]],
    [p(r('Coret dobel dua', 12, DOUBLE)), [[72, 148.6, -3.42, 0.6], [72, 148.6, -2.22, 0.6]]],
  ]);
  await check('pangkat menumpang di garis teksnya, indeks bergaris sendiri', [
    [p(r('bbbb', 24, u()) + r('2828', 24, UP + u())), [[72, 151, 3.24, 1.2]]],
    [p(r('Hx', 12, u()) + r('2', 12, UP + u()) + r('Hx', 12, u()) + r('2', 12, DOWN + u()) + r('Hx', 12, u())), [[72, 105.4, 1.66, 0.6], [105.4, 109.5, 2.02, 0.36], [109.5, 124, 1.66, 0.6]]],
  ]);
  const TABS = '<w:tabs><w:tab w:val="left" w:pos="5000"/></w:tabs>';
  await check('tab bergaris bawah tergambar, spasi di ujung baris tidak', [
    [p(r('Nama', 12) + r('\t', 12, u()), TABS), [[100.7, 322, 1.62, 0.6]]],
    [p(r('Nama     ', 12, u())), [[72, 100.6, 1.62, 0.6]]],
  ]);
  await check('spasi di ujung baris ikut bila dokumennya meminta', [[p(r('Nama     ', 12, u())), [[72, 115.7, 1.62, 0.6]]]], '<w:ulTrailSpace/>');
  const item = (id) => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr>`;
  await check('nomor daftar hanya bergaris bila tingkat daftarnya meminta', [
    [p(r('Hx satu', 12, u()), item(1)), [[90, 99, 1.62, 0.6], [108, 145, 1.62, 0.6]]],
    [p(r('Hx tiga', 12, u()), `${item(2)}<w:rPr>${u()}</w:rPr>`), [[108, 143.7, 1.62, 0.6]]],
  ]);
  await check('garis ganda, tebal, dan per kata', [
    [p(r('Kata dua kata', 12, u('double'))), [[72, 137.9, 0.9, 0.36], [72, 137.9, 2.22, 0.36]]],
    [p(r('Kata dua', 28, u('double'))), [[72, 172.2, 1.92, 0.72], [72, 172.2, 3.96, 0.72]]],
    [p(r('Kata dua', 28, u('thick'))), [[72, 172.2, 2.58, 2.04]]],
    [p(r('Kata dua kata', 12, u('words'))), [[72, 94.6, 1.62, 0.6], [97.6, 114.9, 1.62, 0.6], [117.9, 137.9, 1.62, 0.6]]],
  ]);
  const dashes = { dotted: [1.44, 1.44], dash: [3.96, 1.92], dashLongHeavy: [7.92, 3.96], dotDash: [3, 0.96, 0.96, 0.96], dotDotDash: [2.16, 0.72, 0.72, 0.72, 0.72, 0.72] };
  const patterns = await strokes([...Object.keys(dashes), 'wave'].map((kind) => p(r('Kata dua kata', 12, u(kind)))));
  const wave = patterns.pop()?.[0];
  checkThat('garis putus-putus berpola sama, gelombang bergelombang', Object.values(dashes).every((dash, index) => String(patterns[index][0]?.dash) === String(dash)) && wave?.wavy && Math.abs(wave.h - 0.96) < 0.2, `${patterns.map(([line]) => line?.dash.join(' ')).join(' | ')} ; ${wave?.h}`);
}

/* ====================================== Word -> PDF: highlighting, shading, automatic colour */
console.log('\nWord -> PDF — sorotan dan arsiran teks');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const PACK = 'http://schemas.openxmlformats.org/package/2006';
  const TIMES = 'Times New Roman';
  const r = (text, extra = '', size = 12) =>
    `<w:r><w:rPr><w:rFonts w:ascii="${TIMES}" w:hAnsi="${TIMES}"/>${extra}<w:sz w:val="${size * 2}"/></w:rPr>${text === '\t' ? '<w:tab/>' : `<w:t xml:space="preserve">${text}</w:t>`}</w:r>`;
  const p = (runs, props = '') => `<w:p><w:pPr>${props}</w:pPr>${runs}</w:p>`;
  const glow = (color = 'yellow') => `<w:highlight w:val="${color}"/>`;
  const shade = (fill, pattern = 'clear', color = 'auto') => `<w:shd w:val="${pattern}" w:color="${color}" w:fill="${fill}"/>`;
  const lines = (value, rule = 'auto') => `<w:spacing w:line="${value}" w:lineRule="${rule}"/>`;
  const build = (body) =>
    zipSync({
      '[Content_Types].xml': strToU8(`<Types xmlns="${PACK}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${MIME}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${MIME}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${MIME}.settings+xml"/><Override PartName="/word/numbering.xml" ContentType="${MIME}.numbering+xml"/></Types>`),
      '_rels/.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`),
      'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${PACK}/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/><Relationship Id="n" Type="${REL}/numbering" Target="numbering.xml"/></Relationships>`),
      'word/styles.xml': strToU8(`<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${TIMES}" w:hAnsi="${TIMES}"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`),
      'word/settings.xml': strToU8(`<w:settings ${W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
      'word/numbering.xml': strToU8(`<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`),
      'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    });
  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));

  /** The first page: its texts with their colours, and its filled boxes. */
  const read = async (body) => {
    const bytes = await convertDocxToPdf(build(body), { loadFont });
    const page = await (await pdfjs.getDocument({ data: (bytes.bytes ?? bytes).slice(), verbosity: 0 }).promise).getPage(1);
    const height = page.view[3];
    const texts = (await page.getTextContent()).items.filter((item) => item.str.trim()).map((item) => ({ text: item.str.trim(), y: height - item.transform[5] }));
    const { fnArray, argsArray } = await page.getOperatorList();
    let fill = '#000000';
    let origin = [0, 0];
    const saved = [];
    const boxes = [];
    const inks = [];
    fnArray.forEach((fn, index) => {
      const args = argsArray[index];
      if (fn === pdfjs.OPS.save) saved.push([fill, origin]);
      else if (fn === pdfjs.OPS.restore) [fill, origin] = saved.pop() ?? [fill, origin];
      else if (fn === pdfjs.OPS.transform) origin = [origin[0] + args[4], origin[1] + args[5]];
      else if (fn === pdfjs.OPS.setFillRGBColor) fill = args[0];
      else if (fn === pdfjs.OPS.showText) {
        const text = args[0].map((glyph) => glyph?.unicode ?? '').join('').trim();
        if (text) inks.push([text, fill]);
      } else if (fn === pdfjs.OPS.constructPath && args[2] && args[0] !== pdfjs.OPS.stroke && args[0] !== pdfjs.OPS.endPath) {
        const [x1, y1, x2, y2] = args[2];
        boxes.push([origin[0] + x1, origin[0] + x2, height - origin[1] - y2, height - origin[1] - y1, fill]);
      }
    });
    return { texts, boxes, inks };
  };
  const show = (boxes) => boxes.map(([x1, x2, top, bottom, color]) => `${x1.toFixed(1)}–${x2.toFixed(1)} ${top.toFixed(1)}..${bottom.toFixed(1)} ${color}`).join(' | ');
  /** Against [from, to, top, bottom, colour] read off Word's PDF, the heights from the baseline of the last line. */
  const check = async (label, cases) => {
    const wrong = [];
    for (const [body, word] of cases) {
      const { texts, boxes } = await read(body);
      const base = texts[texts.length - 1].y;
      const got = boxes.map(([x1, x2, top, bottom, color]) => [x1, x2, top - base, bottom - base, color]);
      const good = got.length === word.length && word.every((box, index) => box.slice(0, 4).every((value, at) => Math.abs(got[index][at] - value) < 0.35) && got[index][4] === (box[4] ?? '#ffff00'));
      if (!good) wrong.push(show(got) || 'kosong');
    }
    checkThat(label, wrong.length === 0, wrong.join('; '));
  };

  await check('sorotan satu kotak: spasi dan tab ikut, spasi di ujung baris tidak', [
    [p(r('sorot dua kata', glow()) + r(' Hx')), [[72, 139.2, -11.16, 2.64]]],
    [p(r('ujung baris   ', glow())), [[72, 125.7, -11.16, 2.64]]],
    [p(r('Nama') + r('\t', glow()), '<w:tabs><w:tab w:val="left" w:pos="5000"/></w:tabs>'), [[100.7, 322, -11.16, 2.64]]],
    [p(r('dua ', glow()) + r('warna ', glow('cyan')) + r('lagi', glow())), [[72, 92.3, -11.16, 2.64], [92.3, 124.6, -11.16, 2.64, '#00ffff'], [124.6, 142.7, -11.16, 2.64]]],
    [p(r('Hx tiga', glow()), `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr>${glow()}</w:rPr>`), [[90, 143.7, -11.16, 2.64]]],
  ]);
  await check('tinggi sorotan: jarak baris tambahan tidak ikut', [
    [p(r('satu setengah', glow()) + r(' Hx'), lines(360)), [[72, 136.2, -11.16, 2.64]]],
    [p(r('minimal', glow()) + r(' Hx'), lines(400, 'atLeast')), [[72, 112.1, -11.16, 2.64]]],
    [p(r('persis', glow()) + r(' Hx'), lines(400, 'exact')), [[72, 100, -16.08, 3.96]]],
    [p(r('rapat', glow()) + r(' Hx'), lines(200)), [[72, 95.9, -9.36, 2.16]]],
  ]);
  await check('warna sorotan gelap dan pola arsiran', [
    [p(r('warna darkGreen', glow('darkGreen'))), [[72, 154.9, -11.16, 2.64, '#006400']]],
    [p(r('pola arsir', shade('auto', 'pct10'))), [[72, 116.9, -11.16, 2.64, '#e5e5e5']]],
    [p(r('pola arsir', shade('FFFF00', 'pct25', 'FF0000'))), [[72, 116.9, -11.16, 2.64, '#ffbf00']]],
    [p(r('pola arsir', shade('FFFF00', 'solid', '0000FF'))), [[72, 116.9, -11.16, 2.64, '#0000ff']]],
    [p(r('pola arsir', shade('FF0000', 'nil'))), []],
  ]);

  const cell = (fill, content) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${fill && shade(fill)}</w:tcPr>${content}</w:tc>`;
  const box = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="2000000" cy="400000"/><wp:docPr id="1" name="kotak"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="000080"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent>${p(r('Kotak'))}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  const { inks } = await read(
    p(r('3B3B3B', shade('3B3B3B'))) + p(r('3C3C3C', shade('3C3C3C'))) + p(r('C00000', shade('C00000'))) + p(r('D00000', shade('D00000'))) + p(r('Sorot', glow('black'))) +
      p(r('Paragraf') + r('Disorot', glow()) + r('Diarsir', shade('FFFF00')) + r('Merah', '<w:color w:val="FF0000"/>') + r('Otomatis', '<w:color w:val="auto"/>'), shade('000000')) +
      `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell('000080', p(r('Sel')))}${cell('000080', p(r('Terang'), shade('FFFFFF')))}</w:tr></w:tbl>` +
      p(box),
  );
  const [WHITE, BLACK] = ['#ffffff', '#000000'];
  const word = { '3B3B3B': WHITE, '3C3C3C': BLACK, C00000: WHITE, D00000: BLACK, Sorot: BLACK, Paragraf: WHITE, Disorot: WHITE, Diarsir: BLACK, Merah: '#ff0000', Otomatis: WHITE, Sel: WHITE, Terang: BLACK, Kotak: WHITE };
  const seen = Object.fromEntries(inks);
  checkThat('teks berwarna otomatis menjadi putih di atas arsiran gelap', Object.entries(word).every(([text, color]) => seen[text] === color), JSON.stringify(seen));

  // Word: a 36 pt space leaves the line as it is, 13.8 pt; tight lines move their text up too.
  const steps = async (body) => {
    const { texts } = await read(body);
    const heights = [...new Set(texts.map(({ y }) => y.toFixed(1)))].map(Number);
    return heights.slice(1).map((y, index) => y - heights[index]);
  };
  const near = (got, expected) => got.length === expected.length && expected.every((value, index) => Math.abs(got[index] - value) < 0.25);
  const Hx = p(r('Hx'));
  const spaced = await steps(Hx + p(r('aa') + r(' ', '', 36) + r('bb')) + Hx + p(r(' ', '', 36)) + Hx + p(r('aa') + r(' ', '', 36) + r('bb'), lines(360)) + Hx);
  checkThat('spasi berukuran besar tidak meninggikan barisnya', near(spaced, [13.8, 13.8, 27.6, 13.8, 20.7]), spaced.map((value) => value.toFixed(1)).join(' '));
  const tight = await steps(Hx + p(r('Hx'), lines(120)) + p(r('Hx'), lines(168)) + p(r('Hx'), lines(216)) + Hx);
  checkThat('jarak baris di bawah satu merapatkan bagian atas dan bawah teksnya', near(tight, [8.2, 9.2, 11.9, 13.5]), tight.map((value) => value.toFixed(1)).join(' '));
}

/* ========================================= Word -> PDF: table styles */
console.log('\nWord -> PDF — gaya tabel');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const TIMES = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>';
  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));

  const shade = (fill, pattern = 'clear') => `<w:shd w:val="${pattern}" w:color="auto" w:fill="${fill}"/>`;
  const SIDES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
  /** Borders as { side: [colour, eighths of a point, style] }. */
  const borders = (name, sides) =>
    `<w:${name}>${SIDES.filter((side) => side in sides).map((side) => (([color, size = 8, style = 'single']) => `<w:${side} w:val="${style}" w:sz="${size}" w:space="0" w:color="${color}"/>`)(sides[side])).join('')}</w:${name}>`;
  const cellBorders = (sides) => borders('tcBorders', sides);
  const black = borders('tblBorders', Object.fromEntries(SIDES.map((side) => [side, ['000000', 4]])));
  const none = ['auto', 0, 'nil'];
  const part = (type, cell, run = '', para = '') =>
    `<w:tblStylePr w:type="${type}">${para && `<w:pPr>${para}</w:pPr>`}${run && `<w:rPr>${run}</w:rPr>`}${cell && `<w:tcPr>${cell}</w:tcPr>`}</w:tblStylePr>`;
  const style = (id, { parts = '', table = black, cell = '', run = '', para = '', base = 'Dasar', bands = [1, 1] } = {}) =>
    `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="${base}"/>${para && `<w:pPr>${para}</w:pPr>`}${run && `<w:rPr>${run}</w:rPr>`}<w:tblPr>${bands ? `<w:tblStyleRowBandSize w:val="${bands[0]}"/><w:tblStyleColBandSize w:val="${bands[1]}"/>` : ''}${table}</w:tblPr>${cell && `<w:tcPr>${cell}</w:tcPr>`}${parts}</w:style>`;
  /** F, L: first and last row; f, l: first and last column; h, v: bands of rows and columns. */
  const look = (flags) =>
    `<w:tblLook ${[['firstRow', 'F'], ['lastRow', 'L'], ['firstColumn', 'f'], ['lastColumn', 'l']].map(([name, flag]) => `w:${name}="${flags.includes(flag) ? 1 : 0}"`).join(' ')} w:noHBand="${flags.includes('h') ? 0 : 1}" w:noVBand="${flags.includes('v') ? 0 : 1}"/>`;
  /** A table whose cells say their row and column; `cells` and `rows` add properties, `spans` a row's cell widths. */
  const table = (id, flags, rowCount, columns, { cells = {}, rows = {}, spans = {} } = {}) =>
    `<w:tbl><w:tblPr><w:tblStyle w:val="${id}"/><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/>${flags.startsWith('<') || !flags ? flags : look(flags === '-' ? '' : flags)}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="1200"/>'.repeat(columns)}</w:tblGrid>${Array.from({ length: rowCount }, (_, row) => `<w:tr><w:trPr>${rows[row + 1] ?? ''}</w:trPr>${(spans[row + 1] ?? Array(columns).fill(1)).map((span, column) => `<w:tc><w:tcPr><w:tcW w:w="${1200 * span}" w:type="dxa"/><w:gridSpan w:val="${span}"/>${cells[`${row + 1}${column + 1}`] ?? ''}</w:tcPr><w:p><w:r><w:t>${row + 1}${column + 1}</w:t></w:r></w:p></w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;
  const build = (styles, body, mode = 15) =>
    zipSync({
      '[Content_Types].xml': strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
      'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="t" Type="${REL}/settings" Target="settings.xml"/></Relationships>`),
      'word/styles.xml': strToU8(`<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr>${TIMES}<w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="table" w:default="1" w:styleId="Dasar"><w:name w:val="Normal Table"/><w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>${styles}</w:styles>`),
      'word/settings.xml': strToU8(`<w:settings ${W}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`),
      'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    });

  /** A page's cell texts with their colour and the fill behind them, and its lines. */
  const read = async (styles, body, number = 1, mode = 15) => {
    const bytes = await convertDocxToPdf(build(styles, body, mode), { loadFont });
    const file = await pdfjs.getDocument({ data: (bytes.bytes ?? bytes).slice(), verbosity: 0 }).promise;
    const page = await file.getPage(number);
    const height = page.view[3];
    const { fnArray, argsArray } = await page.getOperatorList();
    let state = { fill: '#000000', stroke: '#000000', width: 1, x: 0, y: 0 };
    const saved = [];
    const boxes = [];
    const lines = [];
    const inks = [];
    fnArray.forEach((fn, index) => {
      const args = argsArray[index];
      if (fn === pdfjs.OPS.save) saved.push({ ...state });
      else if (fn === pdfjs.OPS.restore) state = saved.pop() ?? state;
      else if (fn === pdfjs.OPS.transform) state = { ...state, x: state.x + args[4], y: state.y + args[5] };
      else if (fn === pdfjs.OPS.setFillRGBColor) state.fill = args[0];
      else if (fn === pdfjs.OPS.setStrokeRGBColor) state.stroke = args[0];
      else if (fn === pdfjs.OPS.setLineWidth) state.width = args[0];
      else if (fn === pdfjs.OPS.showText) inks.push(state.fill);
      else if (fn === pdfjs.OPS.constructPath && args[2] && args[0] !== pdfjs.OPS.endPath) {
        const [x1, y1, x2, y2] = args[2];
        const box = { x1: state.x + x1, x2: state.x + x2, y1: height - state.y - y2, y2: height - state.y - y1 };
        if (args[0] === pdfjs.OPS.stroke) lines.push({ ...box, color: state.stroke.slice(1).toUpperCase(), width: state.width });
        else boxes.push({ ...box, color: state.fill.slice(1).toUpperCase() });
      }
    });
    const cells = (await page.getTextContent()).items
      .filter((item) => item.str.trim())
      .map((item, index) => {
        const [x, y] = [item.transform[4], height - item.transform[5]];
        const under = boxes.filter((box) => x > box.x1 && x < box.x2 && y > box.y1 && y < box.y2).pop();
        const font = page.commonObjs.get(item.fontName).name;
        return { text: item.str.trim(), x, y, size: item.height, fill: under?.color ?? '-', ink: inks[index].slice(1).toUpperCase(), bold: /bold/i.test(font), italic: /italic/i.test(font) };
      });
    return { cells, lines, boxes };
  };
  /** The colours behind the cells, row by row, as short names. */
  const NAMES = { '0000FF': 'F', '9999FF': 'L', FF0000: 'f', FF9999: 'l', '00FF00': 'h', '99FF99': 'H', FFFF00: 'v', FFFF99: 'V', '00FFFF': '1', FF00FF: '2', C0C0C0: '3', 808080: '4', '-': '.' };
  const map = async (styles, body) => {
    const { cells } = await read(styles, body);
    const rows = new Map();
    for (const cell of cells) rows.set(cell.y.toFixed(0), (rows.get(cell.y.toFixed(0)) ?? '') + (NAMES[cell.fill] ?? cell.fill));
    return [...rows.values()].join(' ');
  };

  const every = Object.entries({ firstRow: '0000FF', lastRow: '9999FF', firstCol: 'FF0000', lastCol: 'FF9999', band1Horz: '00FF00', band2Horz: '99FF99', band1Vert: 'FFFF00', band2Vert: 'FFFF99' }).map(([type, fill]) => part(type, shade(fill))).join('');
  const corners = Object.entries({ nwCell: '00FFFF', neCell: 'FF00FF', swCell: 'C0C0C0', seCell: '808080' }).map(([type, fill]) => part(type, shade(fill))).join('');
  const colours = style('A', { parts: every }) + style('B', { parts: every + corners }) + style('C', { parts: every, bands: [2, 2] }) + style('D', { parts: every, bands: null });

  // All maps are Word's own, read cell by cell from its PDF export.
  check('baris tepi mengalahkan kolom tepi, dan belang kolom mengalahkan belang baris', await map(colours, table('A', 'FLflhv', 5, 5)), 'FFFFF fvVvl fvVvl fvVvl LLLLL');
  check('sel sudut hanya bila baris dan kolomnya sama-sama menyala', `${await map(colours, table('B', 'FLflhv', 5, 5))} | ${await map(colours, table('B', 'Ff', 3, 3))} | ${await map(colours, table('B', 'F', 2, 3))}`, '1FFF2 fvVvl fvVvl fvVvl 3LLL4 | 1FF f.. f.. | FFF ...');
  check('belang selebar dua, mulai sesudah baris dan kolom pertama', `${await map(colours, table('C', 'Fh', 6, 2))} | ${await map(colours, table('C', 'flv', 1, 7))}`, 'FF hh hh HH HH hh | fvvVVvl');
  check('tanpa ukuran belang di gayanya, tidak ada belang', await map(colours, table('D', 'hv', 2, 3)), '... ...');
  check('bagian yang menyala: dari nama, dari angka lama, atau bawaan', `${await map(colours, table('A', '<w:tblLook w:val="0660"/>', 3, 3))} | ${await map(colours, table('A', '', 3, 3))} | ${await map(colours, table('A', '<w:tblLook w:val="04A0" w:firstRow="0" w:lastRow="1"/>', 3, 3))}`, 'FFF ... LLL | FFF fhh fHH | f.l f.l LLL');
  check('semua baris judul yang diulang dihitung baris pertama', await map(colours, table('A', 'Fh', 4, 2, { rows: { 1: '<w:tblHeader/>', 2: '<w:tblHeader/>' } })), 'FF FF hh HH');
  check('kolom dihitung per sel, bukan per lajur kisi', await map(colours, table('A', 'flv', 4, 5, { spans: { 2: [2, 1, 1, 1], 3: [1, 3, 1], 4: [5] } })), 'fvVvl fvVl fvl f');
  check('arsiran sel sendiri menang, juga yang mengosongkan; "nil" membiarkan', await map(colours, table('A', 'F', 1, 4, { cells: { 11: shade('808080'), 12: shade('auto'), 13: shade('auto', 'nil') } })), '4.FF');

  const chain = style('Induk', { parts: part('firstRow', shade('FF0000'), '<w:b/>') + part('band1Horz', shade('00FF00')) }) + style('Anak', { base: 'Induk', table: '', parts: part('firstRow', '', '<w:color w:val="0000FF"/>') + part('band2Horz', shade('FFFF00')) }) + style('Isi', { base: 'Induk', table: '', cell: shade('808080') });
  const heir = await read(chain, table('Anak', 'Fh', 3, 1));
  check('gaya turunan menambah gaya induk, tetapi format hurufnya mengganti seluruhnya', heir.cells.map((cell) => `${NAMES[cell.fill]}${cell.ink}${cell.bold ? 'B' : ''}`).join(' '), 'f0000FF h000000 v000000');
  check('arsiran untuk semua sel kalah dari arsiran bagian', await map(chain, table('Isi', 'Fh', 3, 2)), 'ff hh 44');

  const letters = style('H', { run: '<w:color w:val="888888"/>', parts: part('firstRow', '', '<w:b/><w:color w:val="FF0000"/>') + part('firstCol', '', '<w:i/><w:color w:val="0000FF"/>') + part('band1Horz', '', '<w:color w:val="00AA00"/>') });
  const type = await read(letters, table('H', 'Ffh', 3, 2));
  check('huruf tebal, miring, dan warnanya digabung dari bagian yang bertemu', type.cells.map((cell) => `${cell.ink}${cell.bold ? 'B' : ''}${cell.italic ? 'I' : ''}`).join(' '), 'FF0000BI FF0000B 0000FFI 00AA00 0000FFI 888888');

  /** Colours and widths of the lines level with a height (or upright at an x), left to right (top to bottom). */
  const across = ({ lines }, y) => lines.filter((line) => line.y2 - line.y1 < line.x2 - line.x1 && Math.abs((line.y1 + line.y2) / 2 - y) < 3).sort((a, b) => a.x1 - b.x1).map((line) => `${line.color}/${line.width}`).join(' ');
  const upright = ({ lines }, y) => lines.filter((line) => line.y2 - line.y1 > line.x2 - line.x1 && line.y1 < y && line.y2 > y).sort((a, b) => a.x1 - b.x1).map((line) => `${line.color}/${line.width}`).join(' ');
  const at = ({ cells }, text) => cells.find((cell) => cell.text === text).y;
  const under = (page, text) => across(page, at(page, text) + 3);

  const ruled = style('H', { parts: part('firstRow', cellBorders({ top: ['FF0000'], left: ['0000FF'], bottom: ['00AA00'], right: ['FF9900'], insideV: none })) });
  const header = await read(ruled, table('H', 'F', 3, 3));
  check('garis baris pertama: tepi luarnya saja, tanpa garis di antara selnya', [across(header, 36.5), upright(header, at(header, '11') - 3), under(header, '11'), upright(header, at(header, '21') - 3)].join(' | '), 'FF0000/1 | 0000FF/1 FF9900/1 | 00AA00/1 | 000000/0.5 000000/0.5 000000/0.5 000000/0.5');
  const meet = style('M', { parts: part('firstRow', cellBorders({ bottom: ['FF0000', 4] })) + part('band1Horz', cellBorders({ top: ['0000FF', 24], bottom: ['00AA00', 4] })) });
  const thick = await read(meet, table('M', 'Fh', 4, 2));
  check('garis dua sel yang bertemu: yang lebih tebal, lalu yang lebih gelap', ['11', '21', '31', '41'].map((text) => under(thick, text)).join(' | '), '0000FF/3 | 000000/0.5 | 0000FF/3 | 00AA00/0.5');
  checkThat('garis tebal itu meminta tempat di antara barisnya', Math.abs(at(thick, '21') - at(thick, '11') - 14.52) < 0.15, String(at(thick, '21') - at(thick, '11')));
  const bandPair = style('P', { bands: [2, 1], parts: part('band1Horz', cellBorders({ top: ['0000FF'], bottom: ['00AA00'], insideH: ['FF0000'] })) });
  const bands = await read(bandPair, table('P', 'h', 4, 2));
  check('garis dalam belang selebar dua', [across(bands, 36.5), under(bands, '11'), under(bands, '21'), under(bands, '31')].join(' | '), '0000FF/1 | FF0000/1 | 00AA00/1 | 000000/0.5');
  const doubled = await read(style('G', { parts: part('lastRow', cellBorders({ top: ['FF0000', 4, 'double'] })) }), table('G', 'L', 3, 1));
  check('garis ganda di atas baris terakhir', under(doubled, '21'), 'FF0000/0.5 FF0000/0.5');
  const ignored = await read(style('O', { cell: cellBorders(Object.fromEntries(SIDES.map((side) => [side, ['FF0000']]))) }), table('O', '-', 2, 2));
  check('garis sel di tingkat gaya tidak dipakai Word', [...new Set(ignored.lines.map((line) => line.color))].join(), '000000');
  const joined = await read(ruled, table('H', 'F', 3, 2, { cells: { 11: '<w:vMerge w:val="restart"/>', 21: '<w:vMerge/>' } }));
  check('sel gabungan memakai garis bawah baris terakhirnya', under(joined, '22'), '000000/0.5');

  const roomy = await read(style('R', { parts: part('firstRow', '<w:tcMar><w:top w:w="200" w:type="dxa"/><w:left w:w="400" w:type="dxa"/></w:tcMar>', '', '<w:spacing w:before="120"/>') }), table('R', 'F', 2, 1));
  const [upper, lower] = roomy.cells;
  checkThat('jarak tepi sel dan jarak paragraf dari bagian gaya', Math.abs(upper.x - lower.x - 14.6) < 0.1 && Math.abs(upper.y - 61.8) < 0.8, JSON.stringify(roomy.cells));

  const bare = style('Z', { parts: part('band1Horz', shade('00FF00')) }) + style('Y', { parts: part('band1Vert', shade('FFFF00')) });
  check('baris atau kolom tepi yang tidak diatur gayanya ikut berbelang', [await map(bare, table('Z', 'FLh', 5, 1)), await map(bare, table('Y', 'flv', 1, 5))].join(' | '), 'h . h . h | v.v.v');

  const loud = style('K', { run: '<w:sz w:val="28"/>', parts: part('firstRow', '', '<w:b/><w:color w:val="0000FF"/>', '<w:jc w:val="right"/>') });
  const nested = await read(loud, table('K', 'F', 1, 2).replace('<w:p>', `${table('Dasar', 'F', 1, 1).replace('>11<', '>dalam<').replaceAll('"1200"', '"900"')}<w:p>`));
  const inside = nested.cells.find((cell) => cell.text === 'dalam');
  checkThat('tabel di dalam tabel tidak mewarisi gaya tabel luarnya', inside && inside.ink === '000000' && !inside.bold && Math.abs(inside.size - 10) < 0.1 && Math.abs(inside.x - 46.8) < 0.3, JSON.stringify(nested.cells));

  const tall = '<w:trHeight w:val="700"/>';
  const set = async (cell) => (await read(style('T', { cell, parts: part('firstRow', '<w:vAlign w:val="bottom"/>') }), table('T', 'F', 1, 1, { rows: { 1: tall } }))).cells[0].y;
  const [low, middle] = [await set(''), await set('<w:vAlign w:val="center"/>')];
  checkThat('perataan tegak di tingkat gaya mengalahkan bagiannya', Math.abs(low - middle - 11.75) < 0.2, `${low} ${middle}`);

  const plain = style('N');
  /** What shows between two cells that ask for these borders, [style, eighths of a point]: red for the upper, blue for the lower. */
  const contest = async (pairs) => {
    const cells = Object.fromEntries(pairs.flatMap(([[one, a], [other, b]], index) => [[`1${index + 1}`, cellBorders({ bottom: ['FF0000', a, one] })], [`2${index + 1}`, cellBorders({ top: ['0000FF', b, other] })]]));
    const { lines } = await read(style('K', { table: '' }), table('K', '-', 2, pairs.length, { cells }));
    return pairs.map((_, index) => lines.find((line) => line.x1 < 66 + 60 * index && line.x2 > 66 + 60 * index)?.color[0] === 'F' ? 'atas' : 'bawah').join(' ');
  };
  check('garis utuh mengalahkan garis putus-putus setebal apa pun', await contest([[['single', 4], ['dashed', 48]], [['dashed', 8], ['single', 8]], [['dotted', 12], ['dashed', 4]], [['dotDash', 8], ['dashed', 12]]]), 'atas bawah bawah atas');
  check('selebihnya tebal garis dikali nomor jenisnya', await contest([[['thick', 4], ['single', 12]], [['single', 8], ['thick', 4]], [['single', 12], ['double', 4]], [['single', 16], ['double', 4]], [['triple', 4], ['single', 24]], [['double', 8], ['thinThickSmallGap', 8]]]), 'bawah bawah bawah atas atas bawah');

  const framed = (width) => borders('tblBorders', { ...Object.fromEntries(['top', 'left', 'bottom', 'right'].map((side) => [side, ['000000', width]])), insideH: ['000000', 4], insideV: ['000000', 4] });
  const edge = async (props, cells = {}) => (await read(style('S', { table: framed(48) }) + plain, table(cells[11] ? 'N' : 'S', '-', 1, 3, { cells }).replace('<w:tblW', `${props}<w:tblW`))).cells[0].x;
  const places = [await edge(''), await edge('<w:jc w:val="center"/>'), await edge('<w:jc w:val="right"/>'), await edge('<w:jc w:val="center"/>', { 11: cellBorders({ left: ['FF0000', 48] }) })];
  // Word, in columns of 90 pt: 44.4, centred 168.05, right 291.77, and centred with one thick side 169.46.
  const wide = [44.4, 168.05 + 45, 291.77 + 90, 169.46 + 45];
  checkThat('tabel diratakan menurut tepi luar garisnya', places.every((x, index) => Math.abs(x - wide[index]) < 0.15), places.map((x) => x.toFixed(2)).join(' '));

  // Tables that run over a page: red above, blue below, green between the rows.
  const outer = borders('tblBorders', { top: ['FF0000', 12], left: ['000000', 4], bottom: ['0000FF', 12], right: ['000000', 4], insideH: ['00AA00', 4], insideV: ['000000', 4] });
  const flowing = style('J', { table: outer, bands: [3, 1], parts: part('firstRow', cellBorders({ top: ['FF00FF', 12], bottom: ['884400', 12] })) + part('band1Horz', cellBorders({ top: ['00AAAA', 16] })) });
  const lowest = ({ lines }) => across({ lines }, Math.max(...lines.filter((line) => line.x2 - line.x1 > 20).map((line) => (line.y1 + line.y2) / 2)));
  const long = table('J', '-', 70, 1);
  const [start, rest] = [await read(flowing, long), await read(flowing, long, 2)];
  check('tabel yang terpotong halaman ditutup dan dibuka dengan garis luarnya', `${lowest(start)} | ${across(rest, 36.75)}`, '0000FF/1.5 | FF0000/1.5');
  checkThat('garis pembuka itu meminta tempat di atas teksnya', Math.abs(rest.cells[0].y - 46.8) < 0.2, String(rest.cells[0].y));
  const again = await read(flowing, table('J', 'Fh', 70, 1, { rows: { 1: '<w:tblHeader/>' } }), 2);
  checkThat('di bawah baris judul yang diulang, jaraknya menurut baris berikutnya', again.cells[0].text === '11' && Math.abs(again.cells[1].y - again.cells[0].y - 12) < 0.15 && under(again, '11') === '884400/1.5', `${again.cells[1].y - again.cells[0].y} ${under(again, '11')}`);
  const inset = Object.fromEntries(Array.from({ length: 70 }, (_, index) => [index + 2, '<w:gridBefore w:val="1"/>']));
  const shifted = await read(flowing, table('J', 'F', 70, 2, { rows: { ...inset, 1: '<w:tblHeader/>' }, spans: Object.fromEntries(Array.from({ length: 69 }, (_, index) => [index + 2, [1]])) }), 2);
  checkThat('begitu pula bila baris itu dimulai dari kolom kedua', Math.abs(shifted.cells[2]?.y - shifted.cells[0]?.y - 12) < 0.15, JSON.stringify(shifted.cells.slice(0, 3)));
  const page = await read(flowing, table('J', '-', 2, 1).replace('<w:t>11</w:t>', Array.from({ length: 80 }, () => '<w:t>x</w:t>').join('<w:br/>')));
  check('baris yang terbelah halaman ditutup dengan garis bawah tabel', lowest(page), '0000FF/1.5');

  const relief = async (kind, color, spacing) => {
    const all = borders('tblBorders', Object.fromEntries(SIDES.map((side) => [side, [color, 24, kind]])));
    const { lines } = await read(plain, table('N', '-', 1, 1).replace('<w:tblW', `${spacing ? '<w:tblCellSpacing w:w="60" w:type="dxa"/>' : ''}${all}<w:tblW`));
    const flat = lines.filter((line) => line.x2 - line.x1 > line.y2 - line.y1).sort((a, b) => a.y1 - b.y1);
    return flat.map((line) => line.color).join(' ');
  };
  check('garis timbul: dua warna hanya bila selnya berjarak, terbalik antara tabel dan sel', [await relief('outset', 'auto', true), await relief('inset', '4472C4', true), await relief('outset', 'auto', false)].join(' | '), 'F0F0F0 A0A0A0 F0F0F0 A0A0A0 | 223962 4472C4 223962 4472C4 | 000000 000000');

  console.log('\nWord -> PDF — lebar kolom tabel');
  const asking = (value, type = 'dxa') => `<w:tblW w:w="${value}" w:type="${type}"/>`;
  const say = (text, props = '') => `<w:p><w:pPr>${props}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  /** Two rows named like t1b1k2; `inside` goes above the name of a cell, and columns are in twips. */
  const sized = (columns, { name = 't1', inside = {}, width = asking(0, 'auto'), fixed = false, props = '', rows = 2, spans = {}, cell } = {}) =>
    `<w:tbl><w:tblPr>${width}${props}${black}${fixed ? '<w:tblLayout w:type="fixed"/>' : ''}</w:tblPr><w:tblGrid>${columns.map((column) => `<w:gridCol w:w="${column}"/>`).join('')}</w:tblGrid>${Array.from({ length: rows }, (_, row) => {
      let from = 0;
      const cells = (spans[row + 1] ?? columns.map(() => 1)).map((span, index) => {
        const own = columns.slice(from, (from += span)).reduce((sum, column) => sum + column, 0);
        return `<w:tc><w:tcPr>${cell ?? `<w:tcW w:w="${own}" w:type="dxa"/>`}<w:gridSpan w:val="${span}"/></w:tcPr>${inside[`${row + 1}${index + 1}`] ?? ''}${say(`${name}b${row + 1}k${index + 1}`)}</w:tc>`;
      });
      return `<w:tr>${cells.join('')}</w:tr>`;
    }).join('')}</w:tbl>`;
  const inner = (columns, { fixed = true, width, ...rest } = {}) => sized(columns, { name: 'd', rows: 1, fixed, width: width ?? asking(columns.reduce((sum, column) => sum + column, 0)), ...rest });
  /** The upright lines level with a cell's name, left to right. */
  const uprights = async (body, name, mode) => {
    const { cells, lines } = await read('', body, 1, mode);
    const y = cells.find((cell) => cell.text === name)?.y - 3;
    return [...new Set(lines.filter((line) => line.x2 - line.x1 < 1 && line.y1 < y && line.y2 > y).map((line) => (line.x1 + line.x2) / 2))].sort((a, b) => a - b);
  };
  /** Word's own positions, read from its PDF export; to a quarter of a point. */
  const checkColumns = async (label, tests) => {
    const found = await Promise.all(tests.map(([body, name, , mode]) => uprights(body, name, mode)));
    const same = found.every((positions, index) => positions.length === tests[index][2].length && positions.every((x, at) => Math.abs(x - tests[index][2][at]) < 0.45));
    checkThat(label, same, found.map((positions) => positions.map((x) => x.toFixed(1)).join(' ')).join(' | '));
  };
  const [pair, big] = [[2400, 2400], inner([4000])];

  await checkColumns('kolom melebar menampung tabel di dalamnya', [
    [sized(pair, { inside: { 11: big } }), 't1b2k1', [36.2, 247.5, 367.4]],
    [sized(pair, { inside: { 12: big } }), 't1b2k1', [36.2, 156.1, 367.4]],
    [sized([2000], { inside: { 11: sized([2000], { name: 'm', rows: 1, inside: { 11: inner([3600]) } }) } }), 't1b2k1', [36.2, 238.7]],
    [sized(pair, { inside: { 11: inner([4000], { props: '<w:tblInd w:w="400" w:type="dxa"/>' }) } }), 't1b2k1', [36.2, 267.8, 387.6]],
  ]);
  await checkColumns('kolom lain menyusut bila lebar tabel ditentukan', [
    [sized(pair, { inside: { 11: big }, width: asking(4800) }), 't1b2k1', [36.2, 247.5, 286.2]],
    [sized([1200, 2400, 3600], { inside: { 11: big }, width: asking(7200) }), 't1b2k1', [36.2, 247.5, 312.2, 396.1]],
    [sized([1500, 3500, 5466], { inside: { 11: big }, width: asking(5000, 'pct') }), 't1b2k1', [36.2, 247.5, 372.2, 559.1]],
    [sized(pair, { inside: { 11: big }, width: asking(9000) }), 't1b2k1', [36.2, 323.2, 486.1]],
  ]);
  await checkColumns('tabel tidak melewati tepi kanan halaman', [
    [sized([3400, 3400, 3400], { inside: { 12: inner([6000]) } }), 't1b2k1', [36.2, 141.8, 453.4, 559.1]],
    [sized([4000, 4000], { inside: { 11: inner([6000]) }, props: '<w:tblInd w:w="1000" w:type="dxa"/>', name: 't20' }), 't20b2k1', [86.2, 397.5, 559.1]],
    [sized([5000, 3000, 6000], { name: 't11' }), 't11b2k1', [36.2, 222, 338.8, 559.1]],
  ]);
  await checkColumns('sel gabungan membagi kebutuhannya menurut isi dan lebar kolomnya', [
    [sized([1000, 2000, 1500], { inside: { 11: inner([7000]) }, spans: { 1: [2, 1] } }), 't1b2k1', [36.2, 177.1, 397.5, 472.7]],
    [sized([1000, 2000, 1500], { inside: { 11: inner([5000]), 21: inner([1800]) }, spans: { 1: [2, 1] } }), 't1b2k1', [36.2, 191.3, 297.6, 372.7]],
    [sized([1000, 3000, 5000], { name: 't15', inside: { 11: inner([3400]), 12: inner([6000]) }, spans: { 1: [2, 1] }, width: asking(9000) }), 't15b2k1', [36.2, 86.2, 217.4, 528.8]],
  ]);
  await checkColumns('kata yang panjang ikut melebarkan, beserta inden dan tabnya', [
    [sized(pair, { inside: { 11: say('W'.repeat(20)) } }), 't1b2k1', [36.2, 235.7, 355.6]],
    [sized(pair, { inside: { 11: say('W'.repeat(15), '<w:ind w:left="400" w:right="200"/>') } }), 't1b2k1', [36.2, 218.6, 338.7]],
    [sized(pair, { inside: { 11: say(`1.</w:t><w:tab/><w:t>${'W'.repeat(13)}`, '<w:ind w:left="720" w:hanging="360"/>') } }), 't1b2k1', [36.2, 216.3, 336.4]],
  ]);
  await checkColumns('tabel berlebar tetap tidak menyesuaikan isinya', [
    [sized(pair, { inside: { 11: big }, fixed: true }), 't1b2k1', [36.2, 156.1, 276.1]],
    [sized(pair, { inside: { 11: say('W'.repeat(20)) }, fixed: true }), 't1b2k1', [36.2, 156.1, 276.1]],
    [sized([3000, 3000], { fixed: true, width: asking(3000) }), 't1b2k1', [36.2, 111.1, 186.2]],
  ]);
  await checkColumns('tabel di dalam sel menyusut selebar selnya bila lebarnya otomatis', [
    [sized([2400], { inside: { 11: inner([3000, 3000], { fixed: false, width: asking(0, 'auto') }) } }), 'db1k1', [36.2, 41.9, 96.1, 150.4, 156.1]],
    [sized([2400], { inside: { 11: inner([1000, 4000], { width: asking(0, 'auto') }) } }), 'db1k1', [36.2, 41.9, 80.7, 150.4, 156.1]],
    [sized([2400], { inside: { 11: inner([500, 500], { width: asking(5000, 'pct') }) } }), 'db1k1', [36.2, 41.9, 96.1, 150.4, 156.1]],
  ]);
  await checkColumns('tabel di dalam sel selalu mulai di tepi teks selnya', [
    [sized([2400], { inside: { 11: inner([1000], { props: '<w:tblInd w:w="-108" w:type="dxa"/>' }) } }), 'db1k1', [36.2, 41.9, 91.9, 156.1]],
    [sized(pair, { inside: { 11: big }, props: '<w:tblInd w:w="0" w:type="dxa"/>' }), 'db1k1', [30.6, 36, 236.2, 241.9, 361.8], 14],
  ]);
  await checkColumns('kolom tanpa lebar sendiri mengikuti teksnya', [
    [sized(pair, { name: 't20', inside: { 11: big }, cell: '<w:tcW w:w="0" w:type="auto"/>' }), 't20b2k1', [36.2, 247.5, 291.1]],
    [sized([1000, 1000, 2000], { name: 't10', cell: '<w:tcW w:w="0" w:type="auto"/>', spans: { 1: [2, 1] }, inside: { 11: say('satu dua tiga empat lima enam tujuh delapan sembilan satu dua tiga empat lima enam tujuh delapan sembilan'), 21: say('satu dua tiga'), 22: say('W'.repeat(10)) } }), 't10b2k1', [36.2, 201.2, 483.9, 527.4]],
  ]);

  // Files of other programs: what the cells ask for, and the grid, need not agree.
  /** Rows of cells as [width, span, text]: twips, a percentage as '25%', or null for none. */
  const asks = (rows, { name = 't1', grid = null, width = asking(0, 'auto'), fixed = false, props = '', rowProps = {} } = {}) => {
    const cellWidth = (value) => (value === null ? '' : `<w:tcW w:w="${typeof value === 'string' ? parseFloat(value) * 50 : value}" w:type="${typeof value === 'string' ? 'pct' : 'dxa'}"/>`);
    const cell = (item, row, index) => {
      const [value, span = 1, text] = Array.isArray(item) ? item : [item];
      return `<w:tc><w:tcPr>${cellWidth(value)}<w:gridSpan w:val="${span}"/></w:tcPr>${text ? say(text) : ''}${say(`${name}b${row}k${index}`)}</w:tc>`;
    };
    return `<w:tbl><w:tblPr>${width}${props}${black}${fixed ? '<w:tblLayout w:type="fixed"/>' : ''}</w:tblPr>${grid ? `<w:tblGrid>${grid.map((column) => `<w:gridCol w:w="${column}"/>`).join('')}</w:tblGrid>` : ''}${rows.map((row, at) => `<w:tr><w:trPr>${rowProps[at + 1] ?? ''}</w:trPr>${row.map((item, index) => cell(item, at + 1, index + 1)).join('')}</w:tr>`).join('')}</w:tbl>`;
  };
  const nine = 'satu dua tiga empat lima enam tujuh delapan sembilan';
  const four = `${nine} `.repeat(4);

  await checkColumns('lebar yang diminta sel mengalahkan kisi, yang terbesar di tiap kolom', [
    [asks([[3600, 1200], [1200, 3600]], { grid: [2400, 2400] }), 't1b2k1', [36.2, 216, 396.1]],
    [asks([[3600, 1200], [1200, 3600]], { grid: [2400, 2400], fixed: true }), 't1b2k1', [36.2, 216.2, 396.1]],
    [asks([[3000, 2000, 1000], [3000, 2000, 1000]], { grid: [100, 100, 100], fixed: true }), 't1b2k1', [36.2, 186.2, 286.1, 336.1]],
    [asks([[3600, 1200], [null, null]], { grid: [2400, 2400], fixed: true }), 't1b2k1', [36.2, 216.2, 336.1]],
  ]);
  await checkColumns('banyaknya kolom menurut selnya, bukan kisinya', [
    [asks([[3000, 2000], [3000, 2000]], { grid: [2400] }), 't1b2k1', [36.2, 186, 286.1]],
    [asks([[3000, 2000], [3000, 2000]], { grid: [2400, 2400, 2400], fixed: true }), 't1b2k1', [36.2, 186.2, 286.1]],
    [asks([[3600, 1200], [3600, 1200]]), 't1b2k1', [36.2, 216, 276.1]],
  ]);
  await checkColumns('kolom yang tidak meminta lebar mengikuti teksnya dan menampung sisanya', [
    [asks([[null, null, null], [null, null, null]], { grid: [100, 100, 100] }), 't1b2k1', [36.2, 74.9, 113.5, 152]],
    [asks([[3600, null], [3600, null]], { name: 't10', width: asking(8000) }), 't10b2k1', [36.2, 216.2, 436]],
    [asks([[4000, [null, 1, four], [null, 1, nine]], [4000, [null, 1, four], [null, 1, nine]]], { width: asking(7000) }), 't1b2k1', [36.2, 236, 329.5, 386]],
    [asks([[null, null, null], [null, null, null]], { grid: [100, 100, 100], width: asking(5000, 'pct') }), 't1b2k1', [36.2, 210.6, 384.9, 559.1]],
  ]);
  await checkColumns('kolom berpersen didahulukan, lalu yang berlebar tetap', [
    [asks([['30%', 1200, 1800], ['30%', 1200, 1800]], { width: asking(9000) }), 't1b2k1', [36.2, 171, 297.1, 486]],
    [asks([['70%', 4000, 4000], ['70%', 4000, 4000]], { width: asking(7000) }), 't1b2k1', [36.2, 281, 333.6, 386]],
    [asks([['50%', 2000], ['50%', 2000]]), 't1b2k1', [36.2, 136, 236.1]],
    [asks([['40%', '20%'], ['40%', '20%']], { name: 't2' }), 't2b2k1', [36.2, 164.9, 229.2]],
    [asks([['40%', '20%'], ['40%', '20%']], { name: 't19', width: asking(5000, 'pct'), fixed: true }), 't19b2k1', [36.2, 384.7, 559.1]],
  ]);
  await checkColumns('kolom tetap yang harus menyusut menyisakan margin selnya', [
    [asks([[3600, 1200], [3600, 1200]], { width: asking(3000), fixed: true }), 't1b2k1', [36.2, 146.2, 186.2]],
    [asks([[3600, 1800], [3600, 1800]], { width: asking(4800), fixed: true }), 't1b2k1', [36.2, 195.7, 276.1]],
  ]);
  const crossed = asks([[1000, 1500, [2000, 2]], [[2600, 3], 1200]]);
  await checkColumns('sel gabungan menetapkan tepi kolom dari kiri ke kanan', [
    [asks([[[6000, 2], 1500], [1200, 1800, 1500]]), 't1b2k1', [36.2, 96.2, 336, 411]],
    [asks([[[3000, 2], 1500], [1500, [4000, 2]]]), 't1b2k1', [36.2, 111.2, 311]],
    [asks([[[5000, 2], 900], [null, 1200, 900]]), 't1b2k1', [36.2, 134.1, 286, 331.1]],
    [crossed, 't1b1k1', [36.2, 86.1, 161.1, 261.1]],
    [crossed, 't1b2k1', [36.2, 166.1, 261]],
  ]);
  await checkColumns('baris yang mulai lebih kanan atau berakhir lebih awal ikut dihitung', [
    [asks([[1200, 1800, 900], [1800, 900]], { grid: [1500, 1500, 1500], rowProps: { 2: '<w:gridBefore w:val="1"/><w:wBefore w:w="2000" w:type="dxa"/>' } }), 't1b1k1', [36.2, 136.2, 226.2, 271]],
    [asks([[1200, 1800, 900], [1200, 1800]], { grid: [1500, 1500, 1500] }), 't1b1k1', [36.2, 96.2, 186, 261]],
  ]);

  const placed = async (body, names) => {
    const { cells } = await read('', body);
    return names.map((name) => cells.find((cell) => cell.text === name)?.x ?? NaN);
  };
  const spaced = (width) => asks([[1200, 1800, 900], [1200, 1800, 900]], { width, props: '<w:tblCellSpacing w:w="60" w:type="dxa"/>' });
  const texts = ['t1b1k1', 't1b1k2', 't1b1k3'];
  const gaps = [...(await placed(spaced(asking(0, 'auto')), texts)), ...(await placed(spaced(asking(6000)), texts))];
  checkThat('jarak antarsel ditambahkan di luar lebar yang diminta sel', gaps.every((x, index) => Math.abs(x - [48.1, 114.1, 210.2, 48.1, 139.1, 272.5][index]) < 0.3), gaps.map((x) => x.toFixed(1)).join(' '));
  const heavy = black.replaceAll('w:sz="4"', 'w:sz="24"');
  const tight = asks([[null], [null]], { name: 't19', props: '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>' }).replace(black, heavy);
  const [upright19, [start19]] = [await uprights(tight, 't19b2k1'), await placed(tight, ['t19b1k1'])];
  checkThat('garis yang lebih tebal daripada margin sel menggeser teks dan melebarkan kolom', Math.abs(start19 - 39) < 0.15 && [37.5, 73.3].every((x, index) => Math.abs(x - upright19[index]) < 0.2), `${start19} ${upright19.join(' ')}`);

  console.log('\nWord -> PDF — halaman baru di dalam tabel');
  const NEW = '<w:pageBreakBefore/>';
  const KEEP = '<w:keepNext/>';
  const TITLE = '<w:tblHeader/>';
  const cut = (type) => `</w:t><w:br w:type="${type}"/><w:t>`;
  /** Rows of two cells named a1, b1, …; `own` replaces what is in a cell. */
  const rowsOf = (count, own = {}, { rows = {}, merge = {} } = {}) =>
    `<w:tbl><w:tblPr>${asking(8000)}${black}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${Array.from({ length: count }, (_, row) => `<w:tr><w:trPr>${rows[row + 1] ?? ''}</w:trPr>${['a', 'b'].map((side) => `${side}${row + 1}`).map((name) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${merge[name] ?? ''}</w:tcPr>${own[name] ?? say(name)}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;
  /** The names on each page, line by line, and where they stand. */
  const pagesOf = async (body, mode) => {
    const bytes = await convertDocxToPdf(build('', body, mode), { loadFont });
    const file = await pdfjs.getDocument({ data: (bytes.bytes ?? bytes).slice(), verbosity: 0 }).promise;
    const pages = [];
    for (let number = 1; number <= file.numPages; number++) {
      const page = await file.getPage(number);
      pages.push((await page.getTextContent()).items.filter((item) => item.str.trim()).map((item) => ({ text: item.str.trim(), x: item.transform[4], y: page.view[3] - item.transform[5] })).sort((a, b) => Math.round(a.y - b.y) || a.x - b.x));
    }
    return pages;
  };
  const checkPages = async (label, tests) => {
    const found = await Promise.all(tests.map(async ([body, , mode]) => (await pagesOf(say('atas') + body + say('bawah'), mode)).map((page) => page.map((item) => item.text).join(' ')).join(' | ')));
    check(label, found.join(' // '), tests.map(([, expected]) => expected).join(' // '));
  };

  await checkPages('baris pindah halaman bila paragraf pertama sel pertamanya memintanya', [
    [rowsOf(2, { a1: say('a1', NEW) }), 'atas | a1 b1 a2 b2 bawah'],
    [rowsOf(3, { a2: say('a2', NEW), a3: say('a3', NEW) }), 'atas a1 b1 | a2 b2 | a3 b3 bawah'],
    [rowsOf(2, { a2: `${rowsOf(1, { a1: say('d', NEW), b1: say('e') }).replaceAll('4000', '1500').replace('8000', '3000')}${say('a2')}` }), 'atas a1 b1 | d e b2 a2 bawah'],
  ]);
  await checkPages('permintaan di tempat lain dalam tabel diabaikan', [
    [rowsOf(2, { b1: say('b1', NEW), b2: say('b2', NEW) }), 'atas a1 b1 a2 b2 bawah'],
    [rowsOf(2, { a2: say('a2') + say('c', NEW) }), 'atas a1 b1 a2 b2 c bawah'],
  ]);
  await checkPages('baris judul diulang di atas baris yang pindah', [
    [rowsOf(3, { a3: say('a3', NEW) }, { rows: { 1: TITLE } }), 'atas a1 b1 a2 b2 | a1 b1 a3 b3 bawah'],
    [rowsOf(2, { a2: say('a2', NEW) }, { rows: { 1: TITLE } }), 'atas | a1 b1 | a1 b1 a2 b2 bawah'],
    [rowsOf(2, { a2: say('a2', NEW) }, { rows: { 1: TITLE } }), 'atas a1 b1 | a1 b1 a2 b2 bawah', 14],
    [rowsOf(3, { a2: say('a2', NEW) }, { rows: { 1: TITLE, 2: TITLE } }), 'atas a1 b1 a2 b2 a3 b3 bawah'],
  ]);
  await checkPages('baris yang menempel pada baris di atasnya tidak pindah, kecuali di Word 2010', [
    [rowsOf(2, { a1: say('a1', KEEP), a2: say('a2', NEW) }), 'atas a1 b1 a2 b2 bawah'],
    [rowsOf(2, { a1: say('a1', KEEP), a2: say('a2', NEW) }), 'atas a1 b1 | a2 b2 bawah', 14],
  ]);
  const fourLines = ['p', 'q', 'r', 's'].map((name) => say(name)).join('');
  const joinedInTable = rowsOf(4, { a3: say('a3', NEW), b2: fourLines, b3: '<w:p/>' }, { merge: { b2: '<w:vMerge w:val="restart"/>', b3: '<w:vMerge/>' } });
  await checkPages('sel yang digabung tegak terbelah di baris yang pindah', [
    [joinedInTable, 'atas a1 b1 a2 p | a3 q r s a4 b4 bawah'],
    [joinedInTable, 'atas a1 b1 a2 p q r s | a3 a4 b4 bawah', 14],
  ]);
  const [, over = []] = await pagesOf(joinedInTable);
  // Word: a3 at 45.9 and, below the three lines beside it, a4 at 80.9.
  checkThat('baris itu setinggi sisa isinya', Math.abs(over[0]?.y - 45.9) < 0.2 && Math.abs(over.find((item) => item.text === 'a4')?.y - 80.9) < 0.3, JSON.stringify(over));
  await checkPages('pemisah halaman dan kolom di dalam sel diabaikan, tanpa ganti baris', [
    [rowsOf(2, { a2: say(`dua${cut('page')} kata`), b2: say(`b${cut('column')} dua`) }), 'atas a1 b1 dua kata b dua bawah'],
  ]);
  const lead = Array.from({ length: 65 }, () => say('i')).join('');
  const after = async (body) => (await pagesOf(lead + say('ikut', KEEP) + body))[0].some((item) => item.text === 'ikut');
  check('paragraf yang menempel ke bawah tidak ikut pindah dengan yang memulai halaman baru', [await after(say('z', NEW)), await after(rowsOf(2, { a1: say('a1', NEW) })), await after(rowsOf(2))].join(' '), 'true true false');

  console.log('\nWord -> PDF — tetap bersama yang berikutnya');
  /** Rows of which those in `kept` stay with the next one. */
  const keptRows = (count, kept, own = {}, more) => rowsOf(count, { ...Object.fromEntries(kept.map((row) => [`a${row}`, say(`a${row}`, KEEP)])), ...own }, more);
  const lined = (name, count) => Array.from({ length: count }, (_, index) => `${name}${index + 1}`).join('</w:t><w:br/><w:t>');
  /** What Word sets on each page when `room` points are left on the first. */
  const checkKept = async (label, tests) => {
    const found = await Promise.all(
      tests.map(async ([room, body, , mode]) => {
        const filler = `<w:p><w:pPr><w:spacing w:line="${Math.round((769.9 - room) * 20)}" w:lineRule="exact"/></w:pPr><w:r><w:t>i</w:t></w:r></w:p>`;
        return (await pagesOf(filler + body + say('z'), mode)).map((page) => page.map((item) => item.text).join(' ')).join(' | ');
      }),
    );
    check(label, found.join(' // '), tests.map(([, , expected]) => expected).join(' // '));
  };
  const HEAD = { rows: { 1: TITLE } };
  await checkKept('baris tabel pindah bersama baris yang harus menemaninya', [
    [38, keptRows(5, [3]), 'i a1 b1 a2 b2 | a3 b3 a4 b4 a5 b5 z'],
    [38, keptRows(5, [2, 3]), 'i a1 b1 | a2 b2 a3 b3 a4 b4 a5 b5 z'],
    [38, keptRows(5, [1, 2, 3, 4]), 'i | a1 b1 a2 b2 a3 b3 a4 b4 a5 b5 z'],
    [38, rowsOf(5, { b3: say('b3', KEEP) }), 'i a1 b1 a2 b2 a3 b3 | a4 b4 a5 b5 z'],
    [38, rowsOf(4, { a2: say('a2') + say('c', KEEP) }), 'i a1 b1 a2 b2 c | a3 b3 a4 b4 z'],
  ]);
  await checkKept('baris terakhir menemani teks di bawah tabel, dan teks di atasnya ikut', [
    [38, keptRows(3, [3]), 'i a1 b1 a2 b2 | a3 b3 z'],
    [50, say('k', KEEP) + keptRows(5, [1, 2, 3, 4]), 'i | k a1 b1 a2 b2 a3 b3 a4 b4 a5 b5 z'],
  ]);
  await checkKept('baris yang menempel tidak terbelah; baris berikutnya boleh', [
    [52, rowsOf(3, { a2: say('c1', KEEP) + ['c2', 'c3', 'c4', 'c5', 'c6'].map((name) => say(name)).join('') }), 'i a1 b1 | c1 b2 c2 c3 c4 c5 c6 a3 b3 z'],
    [52, keptRows(3, [2], { a3: say(lined('c', 6)) }), 'i a1 b1 a2 b2 c1 b3 c2 | c3 c4 c5 c6 z'],
    [40, keptRows(3, [2], { a3: say(lined('c', 6)) }), 'i a1 b1 | a2 b2 c1 b3 c2 c3 c4 c5 c6 z'],
    [40, keptRows(3, [2], { a3: say(lined('c', 6)) }), 'i a1 b1 a2 b2 c1 b3 | c2 c3 c4 c5 c6 z', 14],
  ]);
  await checkKept('baris judul ikut pindah, kecuali di Word 2010', [
    [26, keptRows(3, [2], {}, HEAD), 'i | a1 b1 a2 b2 a3 b3 z'],
    [26, keptRows(3, [2], {}, HEAD), 'i a1 b1 | a1 b1 a2 b2 a3 b3 z', 14],
    [15, rowsOf(2, {}, HEAD), 'i a1 b1 | a1 b1 a2 b2 z', 14],
  ]);
  const tallKept = await pagesOf(say('i') + keptRows(80, Array.from({ length: 79 }, (_, index) => index + 1)) + say('z'));
  check('rantai yang lebih tinggi dari satu halaman mulai di halaman baru, lalu terbelah', tallKept.map((page) => `${page[0].text}-${page.at(-1).text}`).join(' '), 'i-i a1-b64 a65-z');
  await checkKept('subjudul berurutan pindah bersama paragraf di bawahnya', [
    [40, say('k', KEEP) + say('l', KEEP) + say('m', KEEP) + say('n'), 'i | k l m n z'],
    [25, say('k', KEEP) + say(lined('m', 4)), 'i | k m1 m2 m3 m4 z'],
    [37, say('k', KEEP) + say(lined('m', 4)), 'i k m1 m2 | m3 m4 z'],
  ]);
  await checkKept('paragraf panjang hanya mengirim dua baris terakhirnya, di Word 2010 seluruhnya', [
    [71, say(lined('k', 6), KEEP) + say('n'), 'i k1 k2 k3 k4 | k5 k6 n z'],
    [71, say(lined('k', 6), KEEP) + say('n'), 'i | k1 k2 k3 k4 k5 k6 n z', 14],
  ]);

  console.log('\nWord -> PDF — sel gabungan yang melewati kaki halaman');
  const several = (name, count) => Array.from({ length: count }, (_, index) => say(`${name}${index + 1}`)).join('');
  /** Rows whose second cells from `from` to `to` are one, holding `body`. */
  const mergedRows = (count, from, to, body, { own = {}, rows = {}, align = '' } = {}) => {
    const spanned = Array.from({ length: to - from + 1 }, (_, index) => from + index);
    return rowsOf(
      count,
      { ...own, ...Object.fromEntries(spanned.map((row) => [`b${row}`, row === from ? body : '<w:p/>'])) },
      { rows, merge: Object.fromEntries(spanned.map((row) => [`b${row}`, `<w:vMerge${row === from ? ' w:val="restart"' : ''}/>${align}`])) },
    );
  };
  await checkKept('isi sel gabungan terbelah di titik pindah halaman', [
    [40, mergedRows(5, 3, 4, several('c', 6)), 'i a1 b1 a2 b2 a3 c1 | a4 c2 c3 c4 c5 c6 a5 b5 z'],
    [64, mergedRows(5, 3, 4, several('c', 6)), 'i a1 b1 a2 b2 a3 c1 c2 a4 c3 | c4 c5 c6 a5 b5 z'],
    [40, mergedRows(6, 2, 5, say('c')), 'i a1 b1 a2 c a3 | a4 a5 a6 b6 z'],
    [90, mergedRows(3, 1, 2, several('c', 75)), `i a1 c1 c2 a2 ${lined('c', 7).split('</w:t><w:br/><w:t>').slice(2).join(' ')} | ${Array.from({ length: 66 }, (_, index) => `c${index + 8}`).join(' ')} | c74 c75 a3 b3 z`],
  ]);
  await checkKept('baris terakhir gabungan yang tidak boleh terbelah pindah utuh', [
    [64, mergedRows(5, 3, 4, several('c', 6), { rows: { 4: '<w:cantSplit/>' } }), 'i a1 b1 a2 b2 a3 c1 | a4 c2 c3 c4 c5 c6 a5 b5 z'],
    [64, mergedRows(5, 3, 4, several('c', 6), { rows: { 4: '<w:trHeight w:val="800"/>' } }), 'i a1 b1 a2 b2 a3 c1 | a4 c2 c3 c4 c5 c6 a5 b5 z'],
  ]);
  await checkKept('baris yang terbelah membawa sel gabungan yang dimulai di sana', [
    [52, mergedRows(5, 3, 4, several('c', 6), { own: { a3: several('d', 4) } }), 'i a1 b1 a2 b2 d1 c1 d2 c2 | d3 c3 d4 c4 c5 a4 c6 a5 b5 z'],
  ]);
  /** Where the named texts stand on the page after the break. */
  const beyond = async (room, body, names) => {
    const filler = `<w:p><w:pPr><w:spacing w:line="${Math.round((769.9 - room) * 20)}" w:lineRule="exact"/></w:pPr><w:r><w:t>i</w:t></w:r></w:p>`;
    const found = (await pagesOf(filler + body))[1] ?? [];
    return names.map((name) => found.find((item) => item.text === name)?.y ?? NaN);
  };
  const near = (found, expected) => found.every((y, index) => Math.abs(y - expected[index]) < 0.6);
  // Word: the restMerged of the merged cell from the top, and the row below it.
  const restMerged = await beyond(64, mergedRows(5, 3, 4, several('c', 6)), ['c4', 'a5']);
  checkThat('sisanya mulai di puncak halaman, dan barisnya setinggi sisa itu', near(restMerged, [45.9, 80.9]), restMerged.join(' '));
  const least = await beyond(76, rowsOf(4, { a2: several('c', 7) }, { rows: { 2: '<w:trHeight w:val="1000"/>' } }), ['c6', 'a3']);
  checkThat('baris bertinggi minimum mendapat tinggi itu juga di halaman berikutnya', near(least, [45.9, 96.4]), least.join(' '));
  const centred = await beyond(30, mergedRows(9, 2, 8, several('c', 2), { align: '<w:vAlign w:val="center"/>' }), ['c2', 'a9']);
  checkThat('sisa sel yang diratakan ke tengah mulai dari atas', near(centred, [45.9, 117.9]), centred.join(' '));
  const lone = (await pagesOf(rowsOf(3, { b2: several('c', 3) }, { merge: { b2: '<w:vMerge w:val="restart"/>' } })))[0];
  const [c1, c3, a3] = ['c1', 'c3', 'a3'].map((name) => lone.find((item) => item.text === name)?.y);
  checkThat('sel yang memulai gabungan tanpa lanjutan tetap diberi ruang', Math.abs(a3 - c1 - 35) < 0.6 && a3 > c3, `${c1} ${c3} ${a3}`);

  console.log('\nWord -> PDF — paragraf yang dijaga utuh di dalam sel');
  const WHOLE = '<w:keepLines/>';
  await checkKept('paragraf yang barisnya dijaga utuh tidak terbelah di dalam sel', [
    [52, rowsOf(3, { a2: say(lined('c', 6), WHOLE) }), 'i a1 b1 | c1 b2 c2 c3 c4 c5 c6 a3 b3 z'],
    [52, rowsOf(3, { b2: say(lined('c', 6), WHOLE) }), 'i a1 b1 | a2 c1 c2 c3 c4 c5 c6 a3 b3 z'],
    [52, rowsOf(3, { a2: say('a2') + say(lined('c', 5), WHOLE) }), 'i a1 b1 a2 b2 | c1 c2 c3 c4 c5 a3 b3 z'],
    [52, rowsOf(3, { a2: say(lined('c', 3), WHOLE) + say(lined('d', 3), WHOLE) }), 'i a1 b1 c1 b2 c2 c3 | d1 d2 d3 a3 b3 z'],
    [64, mergedRows(5, 3, 4, say(lined('c', 6), WHOLE)), 'i a1 b1 a2 b2 a3 | a4 c1 c2 c3 c4 c5 c6 a5 b5 z'],
  ]);
  await checkKept('di Word 2010 ia terbelah seperti biasa', [
    [52, rowsOf(3, { a2: say(lined('c', 6), WHOLE) }), 'i a1 b1 c1 b2 c2 c3 | c4 c5 c6 a3 b3 z', 14],
    [64, mergedRows(5, 3, 4, say(lined('c', 6), WHOLE)), 'i a1 b1 a2 b2 a3 c1 c2 a4 c3 | c4 c5 c6 a5 b5 z', 14],
  ]);
  const lengthy = await Promise.all(
    [rowsOf(3, { a2: say(lined('c', 100), WHOLE) }), rowsOf(3, { a2: several('c', 100) }, { rows: { 2: '<w:cantSplit/>' } })].map(async (body) =>
      (await pagesOf(body)).map((page) => page.filter((item) => item.text.startsWith('c')).length).join(' '),
    ),
  );
  check('yang lebih tinggi dari satu halaman mulai di halaman baru, lalu terbelah tanpa kehilangan teks', lengthy.join(' // '), '0 66 34 // 0 66 34');
  const linked = say('d1') + say('d2', KEEP) + say('d3', KEEP) + several('e', 5);
  await checkKept('paragraf di dalam sel tetap bersama yang berikutnya, kecuali di Word 2010', [
    [52, rowsOf(3, { a2: linked }), 'i a1 b1 d1 b2 | d2 d3 e1 e2 e3 e4 e5 a3 b3 z'],
    [52, rowsOf(3, { b2: linked }), 'i a1 b1 a2 d1 | d2 d3 e1 e2 e3 e4 e5 a3 b3 z'],
    [52, rowsOf(3, { a2: linked }), 'i a1 b1 d1 b2 d2 d3 | e1 e2 e3 e4 e5 a3 b3 z', 14],
  ]);
  /** What each page starts with, where the third row holds `count` lines kept together. */
  const heads = async (count, mode) => (await pagesOf(rowsOf(4, { a3: say(lined('c', count), WHOLE) }, HEAD), mode)).map((page) => page[0].text).join(' ');
  check('baris judul tidak diulang di atas baris utuh yang tidak muat bersamanya', [await heads(64), await heads(66), await heads(66, 14)].join(' // '), 'a1 a1 // a1 c1 a1 // a1 a1');

  console.log('\nWord -> PDF — tabel di dalam sel yang melewati kaki halaman');
  /** A table of one column to stand in a cell, its rows named n1, n2, …; `own` replaces what is in one. */
  const innerTable = (count, own = {}, rows = {}) =>
    `<w:tbl><w:tblPr>${asking(2000)}${black}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${Array.from({ length: count }, (_, index) => index + 1).map((row) => `<w:tr><w:trPr>${rows[row] ?? ''}</w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${own[row] ?? say(`n${row}`)}</w:tc></w:tr>`).join('')}</w:tbl>`;
  const holding = (inner, own = {}) => rowsOf(3, { a2: inner + say('a2'), b2: '<w:p/>', ...own });
  await checkKept('tabel di dalam sel terbelah di antara barisnya, tanpa mengulang judul', [
    [64, holding(innerTable(6)), 'i a1 b1 n1 n2 n3 n4 | n5 n6 a2 a3 b3 z'],
    [64, holding(innerTable(8, {}, { 1: TITLE })), 'i a1 b1 n1 n2 n3 n4 | n5 n6 n7 n8 a2 a3 b3 z'],
    [64, holding(say('d') + innerTable(6)), 'i a1 b1 d n1 n2 n3 | n4 n5 n6 a2 a3 b3 z'],
    [64, holding(innerTable(6), { b2: innerTable(5, Object.fromEntries([1, 2, 3, 4, 5].map((row) => [row, say(`q${row}`)]))) + say('b2') }), 'i a1 b1 n1 q1 n2 q2 n3 q3 n4 q4 | n5 q5 n6 b2 a2 a3 b3 z'],
    [20, holding(innerTable(3)), 'i a1 b1 | n1 n2 n3 a2 a3 b3 z'],
  ]);
  await checkKept('barisnya terbelah di antara teksnya, juga di tabel yang lebih dalam', [
    [64, holding(innerTable(2, { 2: several('m', 6) })), 'i a1 b1 n1 m1 m2 m3 | m4 m5 m6 a2 a3 b3 z'],
    [64, holding(innerTable(2, { 2: several('m', 6) }, { 2: '<w:cantSplit/>' })), 'i a1 b1 n1 | m1 m2 m3 m4 m5 m6 a2 a3 b3 z'],
    [64, holding(innerTable(2, { 2: innerTable(5, Object.fromEntries([1, 2, 3, 4, 5].map((row) => [row, say(`r${row}`)]))).replaceAll('2000', '1500') + say('n2') })), 'i a1 b1 n1 r1 r2 r3 | r4 r5 n2 a2 a3 b3 z'],
  ]);
  await checkKept('judul tabel di dalam sel dan paragraf yang menempel tidak ditinggal, kecuali di Word 2010', [
    [28, holding(innerTable(5, {}, { 1: TITLE })), 'i a1 b1 | n1 n2 n3 n4 n5 a2 a3 b3 z'],
    [28, holding(innerTable(5, {}, { 1: TITLE })), 'i a1 b1 n1 | n2 n3 n4 n5 a2 a3 b3 z', 14],
    [40, holding(say('d1') + say('d2', KEEP) + innerTable(5)), 'i a1 b1 d1 | d2 n1 n2 n3 n4 n5 a2 a3 b3 z'],
  ]);
  const vast = await pagesOf(holding(innerTable(200)));
  check('tabel di dalam sel yang jauh lebih tinggi dari halaman tidak kehilangan baris', vast.flat().filter((item) => /^n\d+$/.test(item.text)).map((item) => item.text).join(' '), Array.from({ length: 200 }, (_, index) => `n${index + 1}`).join(' '));
  const lowerInner = await beyond(64, holding(innerTable(6)), ['n5', 'a2', 'a3']);
  // Word: the inner table's top border comes back below the outer one.
  checkThat('garis atas tabel di dalam sel mendapat tempat di halaman berikutnya', near(lowerInner, [46.3, 70.3, 82.3]), lowerInner.join(' '));

  console.log('\nWord -> PDF — tabel berjarak antarsel yang melewati kaki halaman');
  /** The rows of `body` 3 pt apart, the table's own borders red and those between cells blue, in eighths of a point. */
  const setApart = (body, outerSize = 4, innerSize = 4, kind = 'single') => {
    const sides = { top: ['FF0000', outerSize, kind], left: ['FF0000', outerSize, kind], bottom: ['FF0000', outerSize, kind], right: ['FF0000', outerSize, kind], insideH: ['0000FF', innerSize, kind], insideV: ['0000FF', innerSize, kind] };
    return body.replace(black, `<w:tblCellSpacing w:w="60" w:type="dxa"/>${borders('tblBorders', sides)}`);
  };
  /** The lines of one colour across a page, with `room` points left on the first: where they are, from the body's end on that one. */
  const levels = async (room, body, color, number, mode) => {
    const filler = `<w:p><w:pPr><w:spacing w:line="${Math.round((769.9 - room) * 20)}" w:lineRule="exact"/></w:pPr><w:r><w:t>i</w:t></w:r></w:p>`;
    const { lines } = await read('', filler + body + say('z'), number, mode);
    return lines.filter((line) => line.color === color && line.x2 - line.x1 > 20).sort((a, b) => a.y1 - b.y1 || a.x1 - b.x1).map((line) => ({ ...line, y: (line.y1 + line.y2) / 2 - (number === 1 ? 805.9 : 0) }));
  };
  const checkLevels = async (label, tests) => {
    const wrong = [];
    for (const [room, body, color, number, expected, mode] of tests) {
      const found = (await levels(room, body, color, number, mode)).map((line) => line.y);
      if (found.length !== expected.length || !near(found, expected)) wrong.push(`${found.map((y) => y.toFixed(1)).join(' ')} (Word ${expected.join(' ')})`);
    }
    checkThat(label, wrong.length === 0, wrong.join(' // '));
  };
  const tallRow = (row) => ({ [`a${row}`]: several('c', 8), [`b${row}`]: several('d', 5) });
  const [RED, BLUE] = ['FF0000', '0000FF'];
  await checkLevels('ditutup garis luarnya di kaki halaman, sejauh satu jarak dari selnya', [
    [60, setApart(rowsOf(4)), RED, 1, [-59.7, -0.6]],
    [60, setApart(rowsOf(4)), RED, 2, [36.2, 58.2]],
    [60, setApart(rowsOf(4), 24, 12), RED, 1, [-58.4, -10.0]],
    [60, setApart(rowsOf(4)), RED, 1, [-59.7, -0.6], 14],
    [90, rowsOf(3, { a2: setApart(innerTable(6), 24, 12) + say('a2') }), RED, 1, [-76, -7]],
  ]);
  await checkLevels('begitu pula di bawah baris yang terbelah', [
    [70, setApart(rowsOf(3, tallRow(1)), 24, 12), RED, 1, [-68.4, -5.9]],
    [70, setApart(rowsOf(1, tallRow(1)), 24, 12), RED, 1, [-68.4, -1.4]],
    [90, setApart(rowsOf(3, tallRow(3)), 24, 12), RED, 1, [-88.5, -3.4]],
  ]);
  await checkKept('garis penutup itu meminta tempat', [
    [70, setApart(rowsOf(4), 24, 12), 'i a1 b1 a2 b2 | a3 b3 a4 b4 z'],
    [50, setApart(rowsOf(4), 24, 12), 'i a1 b1 | a2 b2 a3 b3 a4 b4 z'],
    [70, setApart(rowsOf(4), 12, 6, 'double'), 'i a1 b1 a2 b2 | a3 b3 a4 b4 z'],
  ]);
  await checkLevels('semua sel memakai garis dalam tabelnya, juga yang terluar', [
    [70, setApart(rowsOf(1), 24, 12), RED, 1, [-68.4, -36.3]],
    [70, setApart(rowsOf(1), 24, 12), BLUE, 1, [-58.6, -58.6, -45.8, -45.8]],
  ]);
  await checkLevels('garis ganda digambar dua', [[70, setApart(rowsOf(4), 12, 6, 'double'), RED, 1, [-69.2, -66.3, -15.3, -12.4]]]);
  const joinedCell = setApart(mergedRows(5, 2, 4, several('c', 6)), 24, 12);
  const reopened = (await levels(75, joinedCell, BLUE, 2)).filter((line) => line.y < 45);
  checkThat('sisa sel gabungan terbuka di atas', reopened.length === 1 && near([reopened[0].y], [42.9]) && reopened[0].x1 < 60, JSON.stringify(reopened));
  const unsided = setApart(rowsOf(4)).replace('<w:insideV w:val="single"', '<w:insideV w:val="nil"');
  const run = (await levels(64, unsided, BLUE, 2)).map((line) => [line.x1, line.x2]);
  checkThat('tanpa garis tegak, garis datarnya menerus antarsel', run.length === 4 && near(run.flat(), [36.2, 236.2, 236.2, 436.3, 36.2, 236.2, 236.2, 436.3]), JSON.stringify(run));
  const exactly = Object.fromEntries([1, 2, 3, 4].map((row) => [row, '<w:trHeight w:val="400" w:hRule="exact"/>']));
  await checkKept('tinggi "Exactly" mencakup jarak di atas teksnya', [[90, setApart(rowsOf(4, {}, { rows: exactly }), 24, 12), 'i a1 b1 a2 b2 a3 b3 | a4 b4 z']]);
  const resumed = async (mode) => (await beyondIn(mode)).toFixed(1);
  const beyondIn = async (mode) => {
    const filler = `<w:p><w:pPr><w:spacing w:line="${Math.round((769.9 - 75) * 20)}" w:lineRule="exact"/></w:pPr><w:r><w:t>i</w:t></w:r></w:p>`;
    const [, next] = await pagesOf(filler + setApart(rowsOf(3, tallRow(2), HEAD), 24, 12) + say('z'), mode);
    return next.find((item) => /^c\d/.test(item.text)).y;
  };
  const [resumedNew, resumedOld] = [await resumed(15), await resumed(14)];
  checkThat('di bawah judul yang diulang, sisa baris turun selebar garis atas, kecuali di Word 2010', near([Number(resumedNew), Number(resumedOld)], [80.9, 77.9]), `${resumedNew} ${resumedOld}`);
}

/* ==================================== Word -> PDF: turned text in table cells */
console.log('\nWord -> PDF — teks tegak di sel tabel');
{
  const { zipSync, strToU8 } = await import('fflate');
  const { createCanvas } = await import('@napi-rs/canvas');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const swatch = createCanvas(40, 20);
  swatch.getContext('2d').fillRect(0, 0, 40, 20);
  const png = await swatch.encode('png');
  const xmlns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const pack = 'http://schemas.openxmlformats.org/package/2006';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const documentOf = (body, mode, tall) =>
    zipSync({
      '[Content_Types].xml': strToU8(`<Types xmlns="${pack}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="${mime}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="${mime}.settings+xml"/><Override PartName="/word/styles.xml" ContentType="${mime}.styles+xml"/></Types>`),
      '_rels/.rels': strToU8(`<Relationships xmlns="${pack}/relationships"><Relationship Id="d" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`),
      'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${pack}/relationships"><Relationship Id="t" Type="${rel}/settings" Target="settings.xml"/><Relationship Id="s" Type="${rel}/styles" Target="styles.xml"/><Relationship Id="g" Type="${rel}/image" Target="g.png"/></Relationships>`),
      'word/styles.xml': strToU8(`<w:styles ${xmlns}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="table" w:styleId="Putar"><w:name w:val="Putar"/><w:tblPr/><w:tcPr><w:textDirection w:val="btLr"/></w:tcPr></w:style></w:styles>`),
      'word/settings.xml': strToU8(`<w:settings ${xmlns}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`),
      'word/g.png': png,
      'word/document.xml': strToU8(`<w:document ${xmlns}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="${tall}"/><w:pgMar w:top="1000" w:right="1440" w:bottom="1000" w:left="1440" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    });
  const p = (text, { jc = '', size = 20, more = '' } = {}) =>
    `<w:p><w:pPr>${jc && `<w:jc w:val="${jc}"/>`}<w:rPr><w:sz w:val="${size}"/></w:rPr></w:pPr>${text ? `<w:r><w:rPr><w:sz w:val="${size}"/></w:rPr><w:t>${text}</w:t></w:r>` : ''}${more}</w:p>`;
  const cell = (content, width, turn = '', { align = '', props = '' } = {}) =>
    `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="${width ? 'dxa' : 'auto'}"/>${props}${turn && `<w:textDirection w:val="${turn}"/>`}${align && `<w:vAlign w:val="${align}"/>`}</w:tcPr>${content.startsWith('<') ? content : p(content)}</w:tc>`;
  const row = (cells, height = 0, rule = 'atLeast') => `<w:tr><w:trPr>${height ? `<w:trHeight w:val="${height}" w:hRule="${rule}"/>` : ''}</w:trPr>${cells.join('')}</w:tr>`;
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('');
  const table = (rows, { fixed = true, style = '', grid = [1000, 3000, 3000] } = {}) =>
    `<w:tbl><w:tblPr>${style && `<w:tblStyle w:val="${style}"/>`}<w:tblW w:w="${fixed ? grid.reduce((a, b) => a + b, 0) : 0}" w:type="${fixed ? 'dxa' : 'auto'}"/><w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="${fixed ? 'fixed' : 'autofit'}"/><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid.map((column) => `<w:gridCol w:w="${column}"/>`).join('')}</w:tblGrid>${rows.join('')}</w:tbl>`;
  /** One turned cell beside two others. */
  const beside = (content, turn, { height = 1500, rule, ...own } = {}) => table([row([cell(content, 1000, turn, own), cell('biasa', 3000), cell('x', 3000)], height, rule)]);

  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
  const open = async (body, mode = 15, tall = 16838) => {
    const file = documentOf(p('judul', { jc: 'right' }) + body + p('akhir'), mode, tall);
    const bytes = await convertDocxToPdf(file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength), { loadFont });
    return pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise;
  };
  /** A page's texts, from the corner of the table below its first line: how far right and down, and their angle. */
  const textsOn = async (pdf, number = 1) => {
    const page = await pdf.getPage(number);
    return (await page.getTextContent()).items
      .filter((item) => item.str.trim())
      .map(({ str, transform: [a, b, , , x, y] }) => ({ text: str.trim(), x: x - 72, y: page.view[3] - y - 61.7, angle: (Math.round((-Math.atan2(b, a) * 180) / Math.PI) + 360) % 360 }));
  };
  /** Each case: a table, the turn of its texts, and where Word has them. */
  const checkTurned = async (label, cases, mode) => {
    const wrong = [];
    for (const [body, angle, expected] of cases) {
      const texts = await textsOn(await open(body, mode));
      for (const [name, x, y] of expected) {
        const flat = ['biasa', 'biasa saja', 'x', 'akhir', 'isi'].includes(name);
        const found = texts.find((item) => item.text === name && item.angle === (flat ? 0 : angle) && Math.abs(item.x - x) < 0.6 && Math.abs(item.y - y) < 0.6);
        if (!found) wrong.push(`${name} ${x},${y}: ${texts.filter((item) => item.text === name).map((item) => `${item.x.toFixed(1)},${item.y.toFixed(1)} ${item.angle}`).join(' / ') || texts.map((item) => item.text).join('|')}`);
      }
    }
    checkThat(label, wrong.length === 0, wrong.join('; '));
  };
  const long = 'Jumlah penduduk laki-laki dan perempuan menurut kecamatan';

  await checkTurned('teks naik mulai di kiri bawah sel, yang turun di kanan atas', [
    [beside('Jumlah', 'btLr'), 270, [['Jumlah', 15.1, 75.4], ['biasa', 55.7, 9.6]]],
    [beside('Jumlah', 'tbRl'), 90, [['Jumlah', 35.3, 0.3], ['biasa', 55.7, 9.6]]],
    [beside('Jumlah', 'tbRlV'), 90, [['Jumlah', 35.3, 0.3]]],
    [beside('Jumlah', 'lrTbV'), 0, [['Jumlah', 5.7, 9.6]]],
  ]);
  await checkTurned('barisnya sepanjang tinggi baris tabel', [
    [beside(long, 'btLr'), 270, [['Jumlah', 15.1, 75.4], ['penduduk laki-', 27, 75.4], ['laki dan', 38.8, 75.4], ['perempuan', 50.5, 75.4], ['menurut', 62.4, 75.4], ['kecamatan', 74.2, 75.4]]],
    [beside(long, 'tbRl', { rule: 'exact' }), 90, [['Jumlah', 35.3, 0.3], ['penduduk laki-', 23.7, 0.3], ['laki dan', 11.7, 0.3]]],
  ]);
  await checkTurned('perataan paragraf berlaku tegak, perataan selnya mendatar', [
    [beside(p('Jumlah', { jc: 'center' }), 'btLr', { align: 'center' }), 270, [['Jumlah', 28.8, 54]]],
    [beside(p('Jumlah', { jc: 'right' }), 'btLr', { align: 'bottom' }), 270, [['Jumlah', 42.5, 32.6]]],
    [beside(p('Jumlah', { jc: 'center' }), 'tbRl', { align: 'center' }), 90, [['Jumlah', 21.6, 21.7]]],
    [beside(p('Jumlah', { jc: 'right' }), 'tbRl', { align: 'bottom' }), 90, [['Jumlah', 7.9, 43.1]]],
  ]);
  await checkTurned('di Word 2010 margin sisi seberangnya tidak dihitung', [
    [beside('Abc', 'btLr', { align: 'center' }), 270, [['Abc', 31.2, 75.4]]],
    [beside('Abc', 'tbRl', { align: 'center' }), 90, [['Abc', 19, 0.3]]],
    [beside('Abc', 'btLr', { align: 'bottom' }), 270, [['Abc', 47.4, 75.4]]],
    [beside(long, 'btLr', { align: 'center' }), 270, [['Jumlah', 1.7, 75.4], ['kecamatan', 60.7, 75.4]]],
  ], 14);
  await checkTurned('teks tegak tidak meninggikan barisnya', [
    [beside('Jumlah', 'btLr', { height: 0 }), 270, [['Ju', 15.1, 11.7], ['ml', 27, 11.7], ['ah', 38.8, 11.7], ['akhir', 0, 21.6]]],
  ]);
  const only = (...sizes) => table([row(sizes.map((size, index) => cell(p('Abc', { size }), [1000, 3000, 3000][index], 'btLr')))]);
  await checkTurned('bila semua selnya tegak, sel pertama menentukan tingginya', [
    [only(28, 20, 40), 270, [['A', 19, 16.9], ['bc', 35.5, 16.9], ['Ab', 65.2, 16.9], ['akhir', 0, 26.8]]],
    [only(20, 40, 28), 270, [['A', 15.1, 12.1], ['bc', 27, 12.1]]],
  ]);
  const joined = (start) => ({ props: `<w:vMerge${start ? ' w:val="restart"' : ''}/>` });
  const spanning = (content, count, own) => table(Array.from({ length: count }, (_, index) => row([cell(index ? p('') : content, 1000, 'btLr', { ...own, ...joined(!index) }), cell('isi', 3000), cell('x', 3000)])));
  await checkTurned('di sel gabungan, barisnya sepanjang semua baris yang digabung', [
    [spanning('Kelompok umur', 4), 270, [['Kelompok', 15.1, 47.8], ['umur', 27, 47.8], ['isi', 55.7, 45.6]]],
    [spanning(p('Kelompok umur', { jc: 'center' }), 8, { align: 'center' }), 270, [['Kelompok umur', 28.8, 83]]],
  ]);
  const free = (content) => table([row([cell(content, 0, 'btLr'), cell('biasa saja', 0), cell('x', 0)], 1500)], { fixed: false, grid: [1000, 1000, 1000] });
  await checkTurned('kolom otomatis selebar satu baris tiap paragraf tegaknya', [
    [free('Jumlah'), 270, [['Jumlah', 15.1, 75.4], ['biasa saja', 28.6, 9.6], ['x', 84.5, 9.6]]],
    [free(long), 270, [['kecamatan', 74.2, 75.4], ['biasa saja', 28.6, 9.6], ['x', 84.5, 9.6]]],
    [free(p('Satu') + p('Dua')), 270, [['Dua', 27, 75.4], ['biasa saja', 40.5, 9.6]]],
  ]);
  const margins = '<w:tcMar><w:top w:w="100" w:type="dxa"/><w:left w:w="200" w:type="dxa"/><w:bottom w:w="300" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tcMar>';
  await checkTurned('margin sel tetap di sisinya masing-masing', [
    [beside('Jumlah', 'btLr', { props: margins }), 270, [['Jumlah', 19.7, 80.3]]],
    [beside('Jumlah', 'tbRl', { props: margins }), 90, [['Jumlah', 38.9, 5.3]]],
  ]);
  await checkTurned('arah teks dari gaya tabel diabaikan seperti di Word', [
    [table([row([cell('Abc', 1000), cell('biasa', 3000), cell('x', 3000)], 1500)], { style: 'Putar' }), 0, [['Abc', 5.7, 9.6]]],
  ]);

  const parted = await open(Array.from({ length: 20 }, () => p('i')).join('') + table([row([cell(long, 1000, 'btLr'), cell(Array.from({ length: 12 }, (_, index) => p(`b${index}`)).join(''), 3000), cell('x', 3000)])]), 15, 8000);
  const [above, below] = [await textsOn(parted, 1), await textsOn(parted, 2)];
  const turned = (texts) => texts.filter((item) => item.angle === 270).map((item) => item.text).join('|');
  check('di baris yang terbelah halaman, teks tegaknya utuh di bagian pertama', [turned(above), turned(below), below[0].text], ['Jumlah|penduduk|laki-laki dan|perempuan|menurut|kecamatan', '', 'b5']);

  const picture = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="508000" cy="254000"/><wp:docPr id="1" name="g"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="g"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="g"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r><w:r><w:t>cd</w:t></w:r>`;
  const wide = (turn, height) => table([row([cell(p('Ab', { more: picture }), 2000, turn), cell('biasa', 3000), cell('x', 2000)], height)], { grid: [2000, 3000, 2000] });
  await checkTurned('gambar di antara teks tegak mengambil tempat setinggi dirinya', [
    [wide('btLr', 2000), 270, [['Ab', 45.6, 100.3], ['cd', 45.6, 68.2]]],
    [wide('tbRl', 2000), 90, [['Ab', 55, 0.3], ['cd', 55, 32.5]]],
  ]);
  /** The dark part of a page between two corners, seen from the table's. */
  const inked = async (body, [x0, y0, x1, y1]) => {
    const page = await (await open(body)).getPage(1);
    const viewport = page.getViewport({ scale: 2 });
    const canvas = createCanvas(viewport.width, viewport.height);
    const context = canvas.getContext('2d');
    await page.render({ canvasContext: context, viewport, canvas }).promise;
    const at = [(x0 + 72) * 2, (y0 + 61.7) * 2, (x1 - x0) * 2, (y1 - y0) * 2].map(Math.round);
    const { data } = context.getImageData(...at);
    let dark = 0;
    for (let index = 0; index < data.length; index += 4) if (data[index] < 128) dark++;
    return dark / (data.length / 4);
  };
  const upright = [await inked(wide('tbRl', 2000), [55.8, 13, 93.5, 31]), await inked(wide('tbRl', 2000), [56, 45, 94, 95])];
  checkThat('gambar itu sendiri tetap berdiri', upright[0] > 0.98 && upright[1] === 0, upright.join(' '));
  const spilt = await inked(wide('btLr', 0), [20, -9, 95, -1]);
  checkThat('gambar yang lebih tinggi dari barisnya terpotong di sana', spilt === 0, String(spilt));
  const over = [await inked(beside(long, 'btLr'), [51, 15, 90, 74]), await inked(beside(long, 'btLr'), [6, 10, 49, 74])];
  checkThat('baris tegak yang tidak muat terpotong di tepi sel', over[0] === 0 && over[1] > 0.02, over.join(' '));
}

/* ==================================== Word -> PDF: links */
console.log('\nWord -> PDF — tautan');
{
  const { zipSync, strToU8 } = await import('fflate');
  const { createCanvas } = await import('@napi-rs/canvas');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const xmlns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const pack = 'http://schemas.openxmlformats.org/package/2006';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const swatch = createCanvas(40, 20);
  swatch.getContext('2d').fillRect(0, 0, 40, 20);
  const png = await swatch.encode('png');

  let addresses = [];
  const to = (address) => `L${addresses.push(address)}`;
  const r = (text, props = '') => `<w:r><w:rPr>${props}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const p = (content, props = '<w:spacing w:after="120"/>') => `<w:p><w:pPr>${props}</w:pPr>${content}</w:p>`;
  const web = (address, content, anchor = '') => `<w:hyperlink r:id="${to(address)}"${anchor && ` w:anchor="${anchor}"`}>${content}</w:hyperlink>`;
  const inside = (name, content) => `<w:hyperlink w:anchor="${name}">${content}</w:hyperlink>`;
  const mark = (kind) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
  const field = (code, content) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${mark('separate')}${content}${mark('end')}`;
  const start = (name) => `<w:bookmarkStart w:id="1" w:name="${name}"/>`;
  const TAB = '<w:r><w:tab/></w:r>';
  const picture = (address = '', floating = false) => {
    const click = address && `<a:hlinkClick r:id="${to(address)}"/>`;
    const core = `<wp:extent cx="508000" cy="254000"/>${floating ? '<wp:wrapNone/>' : ''}<wp:docPr id="1" name="g">${click}</wp:docPr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="g"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="g"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
    const spaces = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
    const place = '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>3810000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>';
    return `<w:r><w:drawing>${floating ? `<wp:anchor ${spaces} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">${place}${core}</wp:anchor>` : `<wp:inline ${spaces}>${core}</wp:inline>`}</w:drawing></w:r>`;
  };
  /** A text box standing at the left margin, 100 pt down the page. */
  const box = (content) =>
    `<w:r><w:drawing><wp:anchor xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>2540000</wp:posOffset></wp:positionV><wp:extent cx="2540000" cy="508000"/><wp:wrapNone/><wp:docPr id="3" name="k"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="508000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;

  /** The links of a document: page, where they lead, and their edges from the top left. */
  const linksOf = async (body, { header = '' } = {}) => {
    const relationships = (list, more = '') => strToU8(`<Relationships xmlns="${pack}/relationships">${more}${list.map((address, index) => `<Relationship Id="L${index + 1}" Type="${rel}/hyperlink" Target="${address}" TargetMode="External"/>`).join('')}</Relationships>`);
    const file = zipSync({
      '[Content_Types].xml': strToU8(`<Types xmlns="${pack}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="${mime}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${mime}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${mime}.settings+xml"/><Override PartName="/word/header.xml" ContentType="${mime}.header+xml"/></Types>`),
      '_rels/.rels': strToU8(`<Relationships xmlns="${pack}/relationships"><Relationship Id="d" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`),
      'word/_rels/document.xml.rels': relationships(addresses, `<Relationship Id="t" Type="${rel}/settings" Target="settings.xml"/><Relationship Id="s" Type="${rel}/styles" Target="styles.xml"/><Relationship Id="h" Type="${rel}/header" Target="header.xml"/><Relationship Id="g" Type="${rel}/image" Target="g.png"/>`),
      // The header numbers its own relationships.
      'word/_rels/header.xml.rels': relationships(['https://contoh.go.id/kepala']),
      'word/header.xml': strToU8(`<w:hdr ${xmlns}>${header || '<w:p/>'}</w:hdr>`),
      'word/styles.xml': strToU8(`<w:styles ${xmlns}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults></w:styles>`),
      'word/settings.xml': strToU8(`<w:settings ${xmlns}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
      'word/g.png': png,
      'word/document.xml': strToU8(`<w:document ${xmlns}><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="h"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    });
    addresses = [];
    const bytes = await convertDocxToPdf(file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength), { loadFont: async (name) => new Uint8Array(readFileSync(new URL(`../public/fonts/${name}`, import.meta.url))) });
    const pdf = await pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0 }).promise;
    const found = [];
    for (let number = 1; number <= pdf.numPages; number++) {
      const page = await pdf.getPage(number);
      const height = page.view[3];
      for (const { rect, url, dest } of await page.getAnnotations()) {
        const place = dest && [(await pdf.getPageIndex(dest[0])) + 1, dest[2], height - dest[3]];
        found.push({ page: number, to: url ?? `hal ${place[0]}`, place, x0: rect[0], x1: rect[2], top: height - rect[3], bottom: height - rect[1] });
      }
    }
    return found;
  };
  /** Each expected link as Word has it: where it leads, its left and right edges and its top. */
  const checkLinks = (label, found, expected) => {
    const near = (a, b) => Math.abs(a - b) < 1;
    const fits = found.length === expected.length && expected.every(([target, x0, x1, top], index) => found[index].to === target && near(found[index].x0, x0) && near(found[index].x1, x1) && near(found[index].top, top));
    checkThat(label, fits, found.map(({ to: target, x0, x1, top }) => `${target} ${x0.toFixed(1)}-${x1.toFixed(1)} ${top.toFixed(1)}`).join(' | ') || 'tidak ada');
  };

  // The places are those of Word's own export, less the 2 pt it adds at the sides.
  checkLinks('tautan web hanya di kata-katanya, dengan jangkarnya', await linksOf(p(r('Satu ') + web('https://contoh.go.id/a?x=1&amp;y=2', r('tautan web')) + r(' biasa.')) + p(web('https://contoh.go.id/hal', r('dengan jangkar'), 'bagian2'))), [
    ['https://contoh.go.id/a?x=1&y=2', 95.3, 144.3, 72],
    ['https://contoh.go.id/hal#bagian2', 72, 140.9, 89.5],
  ]);
  checkLinks(
    'tautan yang terpotong baris mendapat satu bidang per baris',
    await linksOf(p(r('Paragraf panjang yang sengaja dibuat agar tautannya melewati ujung baris ini, yaitu ') + web('https://contoh.go.id/panjang', r('tautan yang ') + r('terpotong ', '<w:b/>') + r('di ujung baris dan berlanjut')) + r(' lalu selesai.'))),
    [['https://contoh.go.id/panjang', 446.7, 499, 72], ['https://contoh.go.id/panjang', 72, 241.5, 83.5]],
  );

  const chapter = p(r('atas'), '<w:pageBreakBefore/>') + p(r('pengisi'), '') + p(`${start('Judul')}${r('Judul Rujukan', '<w:sz w:val="32"/>')}`, '<w:spacing w:before="480" w:after="240"/>') + p(`${r('Isi paragraf dengan kata ')}${start('Tengah')}${r('tengah')}${r(' di dalamnya.')}`, '<w:ind w:left="720"/>');
  const within = await linksOf(p(inside('Judul', r('ke judul')) + r(' dan ') + inside('tengah', r('ke tengah')) + r(' dan ') + inside('TakAda', r('ke yang tak ada'))) + chapter);
  checkLinks('tautan dalam dokumen; yang tujuannya tak ada bukan tautan', within, [['hal 2', 72, 106.5, 72], ['hal 2', 128.7, 172.6, 72]]);
  const spots = [[2, 69, 95.9], [2, 216, 149.9]];
  checkThat('tujuannya tepat di paragraf atau katanya', within.length === 2 && within.every(({ place }, index) => place.every((value, at) => Math.abs(value - spots[index][at]) < 1.1)), JSON.stringify(within.map(({ place }) => place)));

  checkLinks(
    'medan HYPERLINK, dengan alamat, penanda, atau keduanya',
    await linksOf(p(field('HYPERLINK "https://contoh.go.id/medan"', r('medan web')) + r(' dan ') + field('HYPERLINK \\l "Judul"', r('medan dalam')) + r(' dan ') + field('HYPERLINK "https://contoh.go.id/medan" \\l "frag" \\o "tip"', r('medan fragmen'))) + chapter),
    [['https://contoh.go.id/medan', 72, 123.7, 72], ['hal 2', 145.9, 206.5, 72], ['https://contoh.go.id/medan#frag', 228.8, 298.8, 72]],
  );
  checkLinks('rujukan silang hanya yang diminta menjadi tautan', await linksOf(p(field('PAGEREF Judul \\h', r('2')) + r(' tanpa h ') + field('PAGEREF Judul', r('2')) + field('REF Judul', r('Judul'))) + chapter), [['hal 2', 72, 77.6, 72]]);
  const contents = p(mark('begin') + '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>' + mark('separate') + inside('Judul', r('Judul bab') + TAB + field('PAGEREF Judul \\h', r('2'))) + mark('end'), '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9026"/></w:tabs>');
  checkLinks('baris daftar isi bisa diklik dari judul sampai nomornya', await linksOf(contents + chapter), [['hal 2', 72, 523.3, 72]]);
  checkLinks('penanda di antara paragraf dan di awal daftar isi', await linksOf(p(inside('sela', r('a')) + r(' ') + inside('isi', r('b'))) + p(r('x')) + `${start('sela')}${p(r('y'))}${start('isi')}<w:sdt><w:sdtContent>${p(r('z'))}</w:sdtContent></w:sdt>`).then((found) => found.map((entry) => ({ ...entry, to: `${entry.to} ${Math.floor(entry.place[2] + 0.1)}` }))), [['hal 1 107', 72, 77.6, 72], ['hal 1 124', 80.3, 85.9, 72]]);

  const kinds = await linksOf(p(['mailto:info@contoh.go.id', 'ftp://contoh.go.id/x', 'https://contoh.go.id/é ñ(1)', 'tel:+6221', 'www.contoh.go.id'].map((address) => web(address, r('a'))).join(r(' '))));
  check('surel, ftp, telepon, dan alamat beraksen', kinds.map((entry) => entry.to), ['mailto:info@contoh.go.id', 'ftp://contoh.go.id/x', 'https://contoh.go.id/%C3%A9%20%C3%B1(1)', 'tel:+6221', 'http://www.contoh.go.id/']);
  const unsafe = await linksOf(p(['javascript:alert(1)', 'file:///C:\\data\\x.xlsx', 'berkas/lain.docx', 'https://contoh.go.id/'].map((address) => web(address, r('a'))).join(r(' '))));
  check('skrip dan berkas di komputer penulis tidak menjadi tautan', unsafe.map((entry) => entry.to), ['https://contoh.go.id/']);

  checkLinks(
    'gambar bertautan, di baris, mengambang, dan yang dibungkus tautan',
    await linksOf(p(r('Gambar ') + picture('https://contoh.go.id/gambar') + r(' dan ') + web('https://contoh.go.id/bungkus', picture()) + r(' dan mengambang') + picture('https://contoh.go.id/ambang', true))),
    [['https://contoh.go.id/gambar', 110.9, 150.9, 72], ['https://contoh.go.id/bungkus', 173.1, 213.1, 72], ['https://contoh.go.id/ambang', 372, 412, 72]],
  );
  const cells = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1500"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/><w:textDirection w:val="btLr"/></w:tcPr>${p(web('https://contoh.go.id/tegak', r('tegak')), '')}</w:tc><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${p(web('https://contoh.go.id/sel', r('di sel')), '')}</w:tc></w:tr></w:tbl>`;
  const tabled = await linksOf(cells + p(''));
  checkLinks('tautan di sel tabel, juga yang teksnya tegak', [...tabled].sort((a, b) => a.x0 - b.x0), [['https://contoh.go.id/tegak', 72, 84.3, 122.5], ['https://contoh.go.id/sel', 122.5, 145.8, 72]]);
  const heads = await linksOf(p(r('satu')) + p(r('dua'), '<w:pageBreakBefore/>'), { header: `<w:p><w:hyperlink r:id="L1">${r('kepala surat')}</w:hyperlink></w:p>` });
  check('tautan di kepala halaman ada di tiap halaman', heads.map((entry) => [entry.page, entry.to]), [[1, 'https://contoh.go.id/kepala'], [2, 'https://contoh.go.id/kepala']]);
  const boxed = await linksOf(p(start('luar') + web('https://contoh.go.id/luar', box(p(r('teks ') + inside('luar', r('dalam')), ''))) + r('awal')));
  checkThat('tautan di kotak teks, tanpa mengambil penanda paragraf luarnya', boxed.some(({ place, top }) => place && Math.abs(place[2] - 72) < 1 && Math.abs(top - 200) < 1), JSON.stringify(boxed));
}

/* ================================================== Word -> PDF: equations */
console.log('\nWord -> PDF — persamaan');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const spaces = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
  const times = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr>';
  const math = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/><w:sz w:val="24"/></w:rPr>';
  const words = (text) => `<w:r>${times}<w:t xml:space="preserve">${text}</w:t></w:r>`;
  const r = (text) => `<m:r>${math}<m:t xml:space="preserve">${text}</m:t></m:r>`;
  const part = (name, content) => `<m:${name}>${content.startsWith('<') || !content ? content : r(content)}</m:${name}>`;
  const sub = (base, low) => `<m:sSub>${part('e', base)}${part('sub', low)}</m:sSub>`;
  const sup = (base, high) => `<m:sSup>${part('e', base)}${part('sup', high)}</m:sSup>`;
  const over = (top, bottom) => `<m:f>${part('num', top)}${part('den', bottom)}</m:f>`;
  const sum = `<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>${part('sub', 'i=1')}${part('sup', 'M')}${part('e', 'K')}</m:nary>`;
  const eq = (content) => `<m:oMath>${content.startsWith('<') ? content : r(content)}</m:oMath>`;
  const p = (content, align = 'left') => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="${align}"/></w:pPr>${content}</w:p>`;

  /** Converts paragraphs and returns what stands where, y downwards. */
  const typeset = (...paragraphs) => typeset.page(1, ...paragraphs);
  typeset.page = async (number, ...paragraphs) => {
    const docx = zipSync({
      '[Content_Types].xml': strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
      'word/document.xml': strToU8(`<w:document ${spaces}><w:body>${paragraphs.join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708"/></w:sectPr></w:body></w:document>`),
    });
    const bytes = await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), {
      loadFont: async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url))),
    });
    const page = await (await pdfjs.getDocument({ data: bytes, verbosity: 0 }).promise).getPage(number);
    const items = (await page.getTextContent()).items
      .filter((item) => item.str?.trim())
      .map((item) => ({ text: item.str.trim(), x: item.transform[4], y: 842 - item.transform[5], size: item.height, right: item.transform[4] + item.width }));
    const { fnArray } = await page.getOperatorList();
    return { items, all: items.map((item) => item.text).join(' '), at: (text) => items.find((item) => item.text === text), shapes: fnArray.filter((fn) => fn === pdfjs.OPS.constructPath).length };
  };
  const near = (value, target, slack = 0.3) => value !== undefined && Math.abs(value - target) <= slack;
  const LEFT = 72;
  const RIGHT = 595.3 - 72;

  // Positions below are Word's own, read from its PDF export.
  const scripts = await typeset(p(words('Nilai ') + eq(sub('D', 't') + r('=') + sup('x', '2')) + words(' unit')));
  const [d, t, x, two] = ['D', 't', 'x', '2'].map(scripts.at);
  checkThat('persamaan di dalam kalimat ikut tertulis', d && t && x && two && scripts.all.includes('='), scripts.all);
  checkThat('indeks lebih kecil dan turun 2,4 pt, pangkat naik 4,4 pt', near(t?.y - d?.y, 2.4) && near(d?.y - two?.y, 4.4) && near(t?.size, 8.5) && near(two?.size, 8.5), JSON.stringify(scripts.items));
  checkThat('teks sesudahnya melanjutkan baris yang sama', near(scripts.at('unit')?.y, d?.y) && scripts.at('unit')?.x > two?.right, JSON.stringify(scripts.items));

  const fractions = await typeset(p(words('Rata-rata ') + eq(over('1', 'N')) + words(' saja')), p(words('Sesudah')), p(eq(over('1', 'N'))), p(words('Akhir')));
  const [one, oneLarge] = fractions.items.filter((item) => item.text === '1');
  const [n, nLarge] = fractions.items.filter((item) => item.text === 'N');
  const host = fractions.at('saja');
  checkThat('pecahan di dalam baris: pembilang di atas, penyebut di bawah, bergaris', near(host?.y - one?.y, 7.1) && near(n?.y - host?.y, 6) && fractions.shapes === 2, JSON.stringify(fractions.items));
  checkThat('pecahan yang sendirian di barisnya disetel besar dan di tengah', near(oneLarge?.size, 12) && near(nLarge?.y - oneLarge?.y, 17.2) && near((nLarge?.x + nLarge?.right) / 2, (LEFT + RIGHT) / 2, 1), JSON.stringify(fractions.items));
  checkThat('baris melebar seperlunya untuk pecahan', near(fractions.at('Akhir')?.y - fractions.at('Sesudah')?.y, 40.7, 1), JSON.stringify(fractions.items));

  const sums = await typeset(p(words('Total ') + eq(sum) + words(' sama')), p(eq(sum)));
  const [signSmall, signLarge] = sums.items.filter((item) => item.text.startsWith('∑'));
  const [mSmall, mLarge] = sums.items.filter((item) => item.text === 'M');
  checkThat('batas jumlah: di samping bila di dalam baris, di atas dan bawah bila sendirian', mSmall?.x >= signSmall?.right - 0.5 && mLarge?.x < signLarge?.right && mLarge?.right > signLarge?.x && signLarge?.size > 1.5 * signSmall?.size, JSON.stringify(sums.items));

  const cases = await typeset(
    p(eq(`${sub('R', 't')}${r('=')}<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr><m:e><m:m><m:mr>${part('e', 'P-Q')}</m:mr><m:mr>${part('e', '0')}</m:mr></m:m></m:e></m:d>`) + words(' (2.10)')),
  );
  checkThat('kurung kurawal satu sisi memuat kedua baris kasus', near(cases.at('0')?.y - cases.at('P')?.y, 14.1) && cases.shapes === 1 && !cases.all.includes(') ('), JSON.stringify(cases.items));
  checkThat('tanda hubung di persamaan menjadi tanda kurang', cases.all.includes('−'), cases.all);

  const numbered = await typeset(p(`<m:oMathPara>${eq(`<m:eqArr><m:eqArrPr><m:maxDist m:val="1"/></m:eqArrPr>${part('e', 'E=F#(7)')}</m:eqArr>`)}</m:oMathPara>`));
  checkThat('nomor persamaan di tepi kanan, persamaannya tetap di tengah', near(Math.max(...numbered.items.map((item) => item.right)), RIGHT, 1) && near((numbered.at('E')?.x + numbered.at('F')?.right) / 2, (LEFT + RIGHT) / 2, 1) && !numbered.all.includes('#'), JSON.stringify(numbered.items));

  const long = await typeset(p(words('Jumlah seluruhnya adalah ') + eq(Array.from({ length: 40 }, (_, index) => `a${index}`).join('+')) + words(' selesai')));
  checkThat('persamaan panjang dipotong di antara operasinya, tidak keluar halaman', new Set(long.items.map((item) => Math.round(item.y))).size >= 3 && long.items.every((item) => item.right <= RIGHT + 0.5) && long.all.includes('39'), JSON.stringify(long.items.slice(-4)));

  const signs = await typeset(p(words('Syarat ') + eq('a∈B') + words(' dan ') + eq(`<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>${part('e', 'z')}</m:rad>`)));
  checkThat('tanda yang tidak ada di huruf biasa tetap tergambar', signs.all.includes('∈') && !signs.all.includes('?'), signs.all);
  checkThat('akar digambar mengelilingi isinya', signs.at('z') && signs.shapes === 1, JSON.stringify(signs.items));

  const kept = await typeset(p(words('Isi ') + eq(`<m:belumDikenal><m:e>${r('W')}</m:e></m:belumDikenal><w:del>${r('Z')}</w:del>`) + words(' utuh')));
  // A shape 40 pt below its paragraph, anchored in the last of its lines.
  const box = '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps"><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" behindDoc="0" relativeHeight="5" distT="0" distB="0" distL="0" distR="0"><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>508000</wp:posOffset></wp:positionV><wp:extent cx="1270000" cy="508000"/><wp:wrapNone/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="508000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>' + p(words('Bagan')) + '</w:txbxContent></wps:txbx><wps:bodyPr tIns="0" bIns="0"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>';
  const spill = await typeset.page(2, ...Array.from({ length: 48 }, () => p(words('Isi'))), p(words('kata '.repeat(90)) + box));
  checkThat('bentuk di paragraf yang terpotong halaman dihitung dari puncak halaman barunya', near(spill.at('Bagan')?.y, 72 + 40 + 10.7, 2), JSON.stringify(spill.items.slice(-3)));

  checkThat('bentuk yang belum dikenal tetap tampil isinya, yang dihapus tidak', kept.at('W') && !kept.all.includes('Z'), kept.all);
}

/* ==================================== Word -> PDF: floating tables */
console.log('\nWord -> PDF — tabel mengambang');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const xmlns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const pack = 'http://schemas.openxmlformats.org/package/2006';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  /** Low pages, 400 points: the text runs from 72 to 559.3 across and from 45 to 350 down. */
  const documentOf = (body, mode, header = '', footer = '') => {
    const parts = [['styles', 's'], ['settings', 't'], ['header', 'h'], ['footer', 'f']];
    return zipSync({
      '[Content_Types].xml': strToU8(`<Types xmlns="${pack}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${mime}.document.main+xml"/>${parts.map(([name]) => `<Override PartName="/word/${name}.xml" ContentType="${mime}.${name}+xml"/>`).join('')}</Types>`),
      '_rels/.rels': strToU8(`<Relationships xmlns="${pack}/relationships"><Relationship Id="d" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`),
      'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="${pack}/relationships">${parts.map(([name, id]) => `<Relationship Id="${id}" Type="${rel}/${name}" Target="${name}.xml"/>`).join('')}</Relationships>`),
      'word/styles.xml': strToU8(`<w:styles ${xmlns}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="table" w:default="1" w:styleId="T"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`),
      'word/settings.xml': strToU8(`<w:settings ${xmlns}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${mode}"/></w:compat></w:settings>`),
      'word/header.xml': strToU8(`<w:hdr ${xmlns}>${header || '<w:p/>'}</w:hdr>`),
      'word/footer.xml': strToU8(`<w:ftr ${xmlns}>${footer || '<w:p/>'}</w:ftr>`),
      'word/document.xml': strToU8(`<w:document ${xmlns}><w:body>${body}<w:sectPr>${header && '<w:headerReference w:type="default" r:id="h"/>'}${footer && '<w:footerReference w:type="default" r:id="f"/>'}<w:pgSz w:w="11906" w:h="8000"/><w:pgMar w:top="900" w:right="720" w:bottom="1000" w:left="1440" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:body></w:document>`),
    });
  };
  const p = (text, props = '') => `<w:p><w:pPr>${props}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  /** `count` words that tell where each of them went. */
  const words = (name, count) => p(Array.from({ length: count }, (_, index) => `${name}${index + 1}kata`).join(' '));
  const lines = (count) => Array.from({ length: count }, () => p('i')).join('');
  /** A table of two columns, its cells named: a1 b1, a2 b2, ... */
  const table = (place, count, { name = 'a', width = 3000, props = '', row = '', cells = null } = {}) => {
    const half = width / 2;
    const second = String.fromCharCode(name.charCodeAt(0) + 1);
    const content = cells ?? Array.from({ length: count }, (_, index) => [p(`${name}${index + 1}`), p(`${second}${index + 1}`)]);
    const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('');
    const float = place && `<w:tblpPr w:leftFromText="180" w:rightFromText="180" ${place.replace(/(\w+)=(\S+)/g, 'w:$1="$2"')}/>`;
    return `<w:tbl><w:tblPr>${float}${props.includes('tblOverlap') ? props : ''}<w:tblW w:w="${width}" w:type="dxa"/>${props.includes('tblOverlap') ? '' : props}<w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="${half}"/><w:gridCol w:w="${half}"/></w:tblGrid>${content.map((texts) => `<w:tr><w:trPr>${row}</w:trPr>${texts.map((text) => `<w:tc><w:tcPr><w:tcW w:w="${half}" w:type="dxa"/></w:tcPr>${text}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`;
  };
  const inCell = (content) => table('', 0, { width: 9000, cells: [[p('L1'), p('R1')], [content, p('R2')], [p('L3'), p('R3')]] });
  const TEXT = 'vertAnchor=text horzAnchor=margin';
  const PAGE = 'vertAnchor=page horzAnchor=page';
  const MARGIN = 'vertAnchor=margin horzAnchor=margin';
  const centred = '<w:jc w:val="center"/>';
  const alone = '<w:tblOverlap w:val="never"/>';
  const s = words('s', 40);

  // What each is about, what stands on the page, and where Word puts some of
  // its words, first in a document of Word 2013+, then in one of Word 2010:
  // page, x, baseline. All read from Word's own PDF of these documents.
  const cases = [
    ['letak mendatar dihitung dari tepi halaman', table('vertAnchor=text horzAnchor=page tblpX=2500 tblpY=100', 2) + s,
      'a1@1,130.6,94.4 s1kata@1,72.0,88.9 s2kata@1,284.4,88.9 s11kata@1,72.0,100.4 s12kata@1,284.4,100.4 s20kata@1,72.0,111.9',
      'a1@1,124.9,94.4 s1kata@1,72.0,88.9 s2kata@1,278.8,88.9 s11kata@1,72.0,100.4 s12kata@1,278.8,100.4 s20kata@1,72.0,111.9'],
    ['rata kanan ke tepi halaman dan ke margin', table('vertAnchor=text horzAnchor=page tblpXSpec=right tblpY=100', 2) + p('x') + table(`${TEXT} tblpXSpec=right tblpY=900`, 2, { name: 'c' }) + s,
      'a1@1,450.6,94.4 c1@1,414.6,145.9 s1kata@1,72.0,100.4 s13kata@1,72.0,111.9 s24kata@1,72.0,123.4 s38kata@1,72.0,135.0',
      'a1@1,456.2,94.4 c1@1,420.2,145.9 s1kata@1,72.0,100.4 s13kata@1,72.0,111.9 s24kata@1,72.0,123.4 s38kata@1,72.0,135.0'],
    ['perataan tabelnya sendiri mengalahkan letaknya', table(`${TEXT} tblpX=300 tblpY=100`, 2, { props: centred }) + s,
      'a1@1,246.1,94.4 s1kata@1,72.0,88.9 s6kata@1,399.9,88.9 s11kata@1,72.0,100.4 s15kata@1,399.9,100.4 s19kata@1,72.0,111.9',
      'a1@1,246.1,94.4 s1kata@1,72.0,88.9 s6kata@1,400.0,88.9 s11kata@1,72.0,100.4 s15kata@1,400.0,100.4 s19kata@1,72.0,111.9'],
    ['letak tegak dari margin, teks di atasnya ikut menyingkir', table(`${MARGIN} tblpX=3000 tblpY=200`, 2) + s,
      'a1@1,227.7,64.9 atas1@1,72.0,65.9 atas2@1,72.0,77.3 s1kata@1,72.0,88.9 s17kata@1,72.0,100.4 s31kata@1,72.0,111.9',
      'a1@1,222.1,64.9 atas1@1,72.0,65.9 atas2@1,72.0,77.3 s1kata@1,72.0,88.9 s17kata@1,72.0,100.4 s31kata@1,72.0,111.9'],
    ['letak tegak dari tepi halaman', table(`${PAGE} tblpX=3000 tblpY=3000`, 2) + s,
      'a1@1,155.7,159.9 s1kata@1,72.0,88.9 s17kata@1,72.0,100.4 s31kata@1,72.0,111.9',
      'a1@1,150.0,159.9 s1kata@1,72.0,88.9 s17kata@1,72.0,100.4 s31kata@1,72.0,111.9'],
    ['di tengah dan di dasar margin', table(`${MARGIN} tblpX=1 tblpYSpec=center`, 2) + table(`${MARGIN} tblpX=1 tblpYSpec=bottom`, 2, { name: 'c' }) + s,
      'a1@1,77.7,195.2 c1@1,77.7,335.4 s1kata@1,72.0,88.9 s17kata@1,72.0,100.4 s31kata@1,72.0,111.9',
      'a1@1,72.0,195.2 c1@1,72.0,335.4 s1kata@1,72.0,88.9 s17kata@1,72.0,100.4 s31kata@1,72.0,111.9'],
    ['naik ke atas paragraf jangkarnya', words('m', 30) + table(`${TEXT} tblpX=1 tblpY=-400`, 2) + s,
      'a1@1,77.7,103.9 m1kata@1,72.0,88.9 m15kata@1,231.5,100.4 m23kata@1,231.5,111.9 s1kata@1,231.5,123.4 s12kata@1,72.0,135.0',
      'a1@1,72.0,103.9 m1kata@1,72.0,88.9 m15kata@1,225.9,100.4 m24kata@1,225.9,111.9 s1kata@1,225.9,123.4 s12kata@1,72.0,135.0'],
    ['yang melewati kaki halaman terbelah, teks lanjut di samping sisanya', lines(19) + table(`${TEXT} tblpX=1 tblpY=100`, 5, { row: '<w:cantSplit/>' }) + s,
      'a1@1,77.7,313.0 a3@1,77.7,337.0 a4@2,77.7,54.9 a5@2,77.7,66.9 s1kata@2,231.5,54.4 s12kata@2,231.5,65.9 s21kata@2,231.5,77.3 s30kata@2,72.0,88.9',
      'a1@1,72.0,313.0 a3@1,72.0,337.0 a4@2,72.0,54.9 a5@2,72.0,66.9 s1kata@2,225.9,54.4 s12kata@2,225.9,65.9 s22kata@2,225.9,77.3 s32kata@2,72.0,88.9'],
    ['yang diletakkan dari margin melewati kaki halaman', table(`${MARGIN} tblpX=1 tblpY=5500`, 5) + s,
      'a1@1,77.7,329.9 a2@1,77.7,341.9 a3@2,77.7,54.9 a5@2,77.7,78.9 s1kata@2,231.5,54.4 s12kata@2,231.5,65.9 s21kata@2,231.5,77.3 s30kata@2,231.5,88.9 s39kata@2,72.0,100.4',
      'a1@1,72.0,329.9 a2@1,72.0,341.9 a3@1,72.0,353.9 a5@1,72.0,377.9 s1kata@1,72.0,88.9 s17kata@1,72.0,100.4 s31kata@1,72.0,111.9'],
    ['dua yang letaknya sama persis bersambung', table(`${TEXT} tblpX=1 tblpY=100`, 2) + table(`${TEXT} tblpX=1 tblpY=100`, 2, { name: 'c' }) + s,
      'a1@1,77.7,94.4 c1@1,77.7,118.4 c2@1,77.7,130.4 s1kata@1,231.5,88.9 s12kata@1,231.5,100.4 s21kata@1,231.5,111.9 s30kata@1,231.5,123.4 s39kata@1,231.5,135.0',
      'a1@1,72.0,94.4 c1@1,72.0,118.4 c2@1,72.0,130.4 s1kata@1,225.9,88.9 s12kata@1,225.9,100.4 s22kata@1,225.9,111.9 s32kata@1,225.9,123.4'],
    ['dua di tempat berbeda tidak saling mendorong', table(`${TEXT} tblpX=1 tblpY=100`, 2) + p('x') + table(`${TEXT} tblpX=4500 tblpY=100`, 3, { name: 'c' }) + s,
      'a1@1,77.7,94.4 c1@1,302.7,105.9 x@1,231.5,88.9 s1kata@1,231.5,100.4 s3kata@1,456.6,100.4 s6kata@1,231.5,111.9 s8kata@1,456.6,111.9 s11kata@1,72.0,123.4',
      'a1@1,72.0,94.4 c1@1,297.1,105.9 x@1,225.9,88.9 s1kata@1,225.9,100.4 s3kata@1,450.9,100.4 s6kata@1,225.9,111.9 s8kata@1,450.9,111.9 s11kata@1,72.0,123.4'],
    ['yang tidak boleh bertumpuk bergeser ke sampingnya', table(`${TEXT} tblpX=1 tblpY=100`, 2) + p('x') + table(`${TEXT} tblpX=1500 tblpY=100`, 3, { name: 'c', props: alone }) + s,
      'a1@1,77.7,94.4 c1@1,246.2,105.9 x@1,231.5,88.9 s1kata@1,400.0,100.4 s6kata@1,400.0,111.9 s11kata@1,72.0,123.4 s15kata@1,400.0,123.4 s19kata@1,72.0,135.0',
      'a1@1,72.0,94.4 c1@1,240.5,105.9 x@1,225.9,88.9 s1kata@1,394.4,100.4 s6kata@1,394.4,111.9 s11kata@1,72.0,123.4 s15kata@1,394.4,123.4 s20kata@1,72.0,135.0'],
    ['yang tidak boleh bertumpuk turun bila sampingnya sempit', table(`${TEXT} tblpX=1 tblpY=100`, 2, { width: 6000 }) + p('x') + table(`${TEXT} tblpX=1500 tblpY=100`, 3, { name: 'c', width: 6000, props: alone }) + s,
      'a1@1,77.7,94.4 c1@1,152.7,118.9 x@1,381.6,88.9 s1kata@1,381.6,100.4 s7kata@1,456.6,111.9 s10kata@1,72.0,123.4 s12kata@1,456.6,123.4 s15kata@1,72.0,135.0',
      'a1@1,72.0,94.4 c1@1,147.0,118.9 x@1,375.9,88.9 s1kata@1,375.9,100.4 s7kata@1,450.9,111.9 s10kata@1,72.0,123.4 s11kata@1,450.9,123.4 s14kata@1,72.0,135.0'],
    ['tabel biasa mengisi tempat di sampingnya', table(`${TEXT} tblpX=1`, 5) + p('x') + table('', 2, { name: 'c' }) + s,
      'a1@1,77.7,89.3 x@1,231.5,88.9 c1@1,237.2,100.9 s1kata@1,231.5,124.9 s12kata@1,231.5,136.4 s21kata@1,231.5,147.9 s30kata@1,72.0,159.4',
      'a1@1,72.0,89.3 x@1,225.9,88.9 c1@1,225.9,100.9 s1kata@1,225.9,124.9 s12kata@1,225.9,136.4 s22kata@1,225.9,147.9 s32kata@1,72.0,159.4'],
    ['tabel biasa yang terlalu lebar turun ke bawahnya', table(`${TEXT} tblpX=1`, 5) + p('x') + table('', 2, { name: 'c', width: 9000 }) + s,
      'a1@1,77.7,89.3 x@1,231.5,88.9 c1@1,77.7,150.0 s1kata@1,72.0,174.0 s17kata@1,72.0,185.4 s31kata@1,72.0,196.9',
      'a1@1,72.0,89.3 x@1,225.9,88.9 c1@1,72.0,150.0 s1kata@1,72.0,174.0 s17kata@1,72.0,185.4 s31kata@1,72.0,196.9'],
    ['tabel biasa tidak menabrak yang ada di bawahnya', table(`${MARGIN} tblpX=1 tblpY=3000`, 3) + p('x') + table('', 12, { name: 'c', width: 9000 }) + s,
      'a1@1,77.7,204.9 x@1,72.0,88.9 c1@1,77.7,241.4 c9@1,77.7,337.5 c10@2,77.7,54.9 s1kata@2,72.0,90.9 s17kata@2,72.0,102.4 s31kata@2,72.0,113.9',
      null],
    ['di dalam sel, teks mengalir di sampingnya', inCell(table('vertAnchor=text horzAnchor=text tblpX=700 tblpY=100', 2, { width: 1800 }) + words('k', 14)),
      'a1@1,118.2,106.9 L3@1,77.7,159.4 k1kata@1,212.1,101.3 k3kata@1,212.1,112.9 k5kata@1,212.1,124.4 k7kata@1,77.7,135.9 k13kata@1,77.7,147.4',
      null],
    ['di dalam sel, letaknya dihitung dari sel dan tidak keluar darinya', inCell(table(`${PAGE} tblpX=3000 tblpY=1000`, 2, { width: 1800 }) + words('k', 14)),
      'a1@1,212.2,151.9 L3@1,77.7,176.4 k1kata@1,77.7,101.3 k8kata@1,77.7,112.9 k14kata@1,77.7,124.4',
      'a1@1,206.6,151.9 L3@1,72.0,176.4 k1kata@1,72.0,101.3 k8kata@1,72.0,112.9 k14kata@1,72.0,124.4'],
    ['di dalam sel, sel tumbuh setinggi tabelnya', inCell(table('vertAnchor=text horzAnchor=text tblpX=1', 4, { width: 1800 }) + p('q')),
      'a1@1,83.3,101.9 q@1,177.1,101.3 L3@1,77.7,150.4',
      'a1@1,77.7,101.9 q@1,171.5,101.3 L3@1,72.0,150.4'],
    ['di dalam sel yang terbelah, teks di samping sisanya', lines(19) + inCell(table('vertAnchor=text horzAnchor=text tblpX=1', 5, { width: 1800 }) + words('k', 20)),
      'a1@1,83.3,320.4 a3@1,83.3,344.4 a4@2,83.3,55.4 a5@2,83.3,67.4 L3@2,77.7,112.9 k1kata@2,177.1,54.9 k5kata@2,177.1,66.4 k9kata@2,177.1,77.9 k12kata@2,77.7,89.3 k18kata@2,77.7,100.9',
      'a1@1,77.7,320.4 a3@1,77.7,344.4 a4@2,77.7,55.4 a5@2,77.7,67.4 L3@2,72.0,112.9 k1kata@2,171.5,54.9 k5kata@2,171.5,66.4 k9kata@2,171.5,77.9 k12kata@2,72.0,89.3 k18kata@2,72.0,100.9'],
    ['"Keep lines together" di dalamnya tidak berlaku sejak Word 2013', table(`${TEXT} tblpX=1 tblpY=4000`, 0, { width: 2000, cells: [[words('w', 8).replace('<w:pPr>', '<w:pPr><w:keepLines/>'), p('r1')], [p('a2'), p('r2')]] }) + s,
      'w1kata@1,77.7,289.5 r1@1,127.7,289.5 a2@2,77.7,78.4 s1kata@2,181.6,54.4 s13kata@2,181.6,65.9 s24kata@2,181.6,77.3 s35kata@2,181.6,88.9',
      'w1kata@1,72.0,289.5 r1@1,122.1,289.5 a2@2,72.0,78.4 s1kata@2,175.8,54.4 s14kata@2,175.8,65.9 s25kata@2,175.8,77.3 s36kata@2,175.8,88.9'],
  ];
  // A page's last lines beside an object: how many of them may stand alone.
  const beside = (count, top = 3000, x = 1) => table(`${MARGIN} tblpX=${x} tblpY=${top}`, count);
  const set = (name, count, props) => words(name, count).replace('<w:pPr>', `<w:pPr>${props}`);
  const emu = (points) => points * 12700;
  /** A picture 150 wide and 40 high, `down` below the top of the paragraph it is in. */
  const picture = (down) =>
    `<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${emu(down)}</wp:posOffset></wp:positionV><wp:extent cx="${emu(150)}" cy="${emu(40)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="g"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(150)}" cy="${emu(40)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="CCCCCC"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  const withPicture = (down, count) => words('s', count).replace('</w:pPr>', `</w:pPr>${picture(down)}`);
  const z = p('z');
  const alongside = [
    ['baris pertama tidak ditinggal sendirian sejak Word 2013', beside(12) + lines(22) + words('s', 28) + z,
      's1kata@2,72.0,54.4 s17kata@2,72.0,65.9 z@2,72.0,77.3',
      's1kata@1,225.9,341.9 s12kata@2,72.0,54.4 s26kata@2,72.0,65.9 z@2,72.0,77.3'],
    ['baris di kiri dan kanan objek dihitung satu', beside(12, 3000, 3500) + lines(22) + words('s', 24) + z,
      's1kata@2,72.0,54.4 s17kata@2,72.0,65.9 z@2,72.0,77.3',
      's1kata@1,72.0,341.9 s6kata@1,400.9,341.9 s11kata@2,72.0,54.4 z@2,72.0,65.9'],
    ['baris terakhir tidak pindah sendirian sejak Word 2013, dihitung selebar halaman berikutnya', beside(12) + lines(20) + words('s', 32) + z,
      's1kata@1,231.5,318.9 s12kata@1,231.5,330.5 s21kata@2,72.0,54.4 z@2,72.0,65.9',
      's1kata@1,225.9,318.9 s12kata@1,225.9,330.5 s22kata@1,225.9,341.9 s32kata@2,72.0,54.4 z@2,72.0,65.9'],
    ['yang tinggal sebaris karenanya pindah seluruhnya', beside(12) + lines(21) + words('s', 24) + z,
      's1kata@2,72.0,54.4 s17kata@2,72.0,65.9 z@2,72.0,77.3',
      's1kata@1,225.9,330.5 s12kata@1,225.9,341.9 s22kata@2,72.0,54.4 z@2,72.0,65.9'],
    ['baris penuh di bawah objek dijaga di semua versi', beside(8) + lines(14) + words('s', 110) + z,
      's1kata@1,231.5,249.9 s12kata@1,231.5,261.4 s21kata@1,231.5,272.9 s30kata@1,231.5,284.4 s39kata@1,231.5,295.9 s48kata@1,72.0,307.4 s62kata@1,72.0,318.9 s76kata@1,72.0,330.5 s90kata@2,72.0,54.4 s104kata@2,72.0,65.9 z@2,72.0,77.3',
      's1kata@1,225.9,249.9 s12kata@1,225.9,261.4 s22kata@1,225.9,272.9 s32kata@1,225.9,284.4 s42kata@1,225.9,295.9 s52kata@1,72.0,307.4 s66kata@1,72.0,318.9 s80kata@1,72.0,330.5 s94kata@2,72.0,54.4 s107kata@2,72.0,65.9 z@2,72.0,77.3'],
    ['tanpa penjagaan baris tersisa', beside(12) + lines(22) + set('s', 28, '<w:widowControl w:val="0"/>') + z,
      's1kata@1,231.5,341.9 s12kata@2,72.0,54.4 s26kata@2,72.0,65.9 z@2,72.0,77.3',
      's1kata@1,225.9,341.9 s12kata@2,72.0,54.4 s26kata@2,72.0,65.9 z@2,72.0,77.3'],
    ['"Keep lines together"', beside(12) + lines(20) + set('s', 42, '<w:keepLines/>') + z,
      's1kata@2,72.0,54.4 s17kata@2,72.0,65.9 s31kata@2,72.0,77.3 z@2,72.0,88.8',
      's1kata@2,72.0,54.4 s17kata@2,72.0,65.9 s31kata@2,72.0,77.3 z@2,72.0,88.8'],
    ['"Keep with next" melihat baris sempit paragraf berikutnya', beside(12) + lines(20) + set('s', 2, '<w:keepNext/>') + words('t', 30),
      's1kata@2,72.0,54.4 t1kata@2,72.0,65.9 t17kata@2,72.0,77.3',
      's1kata@1,225.9,318.9 t1kata@1,225.9,330.5 t12kata@1,225.9,341.9 t22kata@2,72.0,54.4'],
    ['"Keep with next" mengirim dua baris terakhirnya', beside(12) + lines(17) + set('s', 46, '<w:keepNext/>') + words('t', 30),
      's1kata@1,231.5,284.4 s12kata@1,231.5,295.9 s21kata@1,231.5,307.4 s30kata@2,72.0,54.4 s44kata@2,72.0,65.9 t1kata@2,72.0,77.3 t17kata@2,72.0,88.8',
      's1kata@1,225.9,284.4 s12kata@1,225.9,295.9 s22kata@1,225.9,307.4 s32kata@1,225.9,318.9 s42kata@1,225.9,330.5 t1kata@1,225.9,341.9 t12kata@2,72.0,54.4 t27kata@2,72.0,65.9'],
    ['paragraf berlanjut di samping objek halaman berikutnya', beside(4, 400) + lines(20) + words('s', 60) + beside(4, 300) + words('t', 20),
      's1kata@1,72.0,318.9 s17kata@1,72.0,330.5 s31kata@1,72.0,341.9 s45kata@2,72.0,54.4 s59kata@2,231.5,65.9 t1kata@2,231.5,77.3 t12kata@2,231.5,88.8',
      's1kata@1,72.0,318.9 s17kata@1,72.0,330.5 s31kata@1,72.0,341.9 s45kata@2,72.0,54.4 s59kata@2,225.9,65.9 t1kata@2,225.9,77.3 t12kata@2,225.9,88.8'],
    ['jarak sesudah paragraf ikut dihitung sebelum Word 2013', beside(12) + lines(20) + set('s', 28, '<w:spacing w:before="20" w:after="240"/>') + z,
      's1kata@1,231.5,319.9 s12kata@1,231.5,331.4 s21kata@1,231.5,342.9 z@2,72.0,54.4',
      's1kata@1,225.9,319.9 s12kata@1,225.9,331.4 s22kata@2,72.0,54.4 z@2,72.0,77.9'],
    ['gambar yang melewati kaki halaman ditarik naik', lines(19) + withPicture(24, 24) + z,
      's1kata@1,72.0,307.4 s17kata@1,231.1,318.9 z@1,231.1,330.5',
      's1kata@1,72.0,307.4 s17kata@1,72.0,318.9 z@1,231.1,330.5'],
    ['gambar yang akan mengenai baris pertama membawa paragrafnya', lines(20) + withPicture(12, 24) + z,
      's1kata@2,72.0,54.4 s17kata@2,231.1,65.9 z@2,231.1,77.3',
      's1kata@1,72.0,318.9 s17kata@1,231.1,330.5 z@1,231.1,341.9'],
  ];
  // A floating table low on a page: what fits below its text decides, wherever it goes.
  const few = words('s', 12);
  /** A table whose cells on the left have so many paragraphs, numbered through. */
  const stacked = (place, counts, first, row) => {
    let number = 0;
    const cells = counts.map((count) => [Array.from({ length: count }, () => p(`a${++number}`)).join(''), p('b')]);
    const made = table(place, 0, { cells, row });
    return first ? made.replace('<w:trPr></w:trPr>', `<w:trPr>${first}</w:trPr>`) : made;
  };
  const heading = '<w:tblHeader/>';
  const LOW = `${MARGIN} tblpX=1 tblpY=300`;
  const low = [
    ['yang tidak muat di bawah jangkarnya', lines(20) + table(LOW, 4) + few + z,
      's1kata@2,72.0,54.4 z@2,231.5,65.9 a1@2,77.7,69.9 a4@2,77.7,105.9',
      'a1@1,72.0,69.9 a3@1,72.0,93.9 a4@2,72.0,54.9 s1kata@2,225.9,54.4 s12kata@2,225.9,65.9 z@2,72.0,77.3'],
    ['yang pas muat di bawah jangkarnya', lines(19) + table(LOW, 4) + few + z,
      'a1@1,77.7,69.9 a4@1,77.7,105.9 s1kata@1,72.0,307.4 z@1,72.0,318.9',
      'a1@1,72.0,69.9 a4@1,72.0,105.9 s1kata@1,72.0,307.4 z@1,72.0,318.9'],
    ['yang diletakkan di bawah jangkarnya', lines(20) + table(`${MARGIN} tblpX=1 tblpY=5500`, 4) + few + z,
      'a1@1,77.7,329.9 a2@1,77.7,341.9 a3@2,77.7,54.9 s1kata@2,231.5,54.4 a4@2,77.7,66.9 s12kata@2,231.5,65.9 z@2,231.5,77.3',
      'a1@1,72.0,329.9 a3@1,72.0,353.9 a4@2,72.0,54.9 s1kata@2,225.9,54.4 s12kata@2,225.9,65.9 z@2,72.0,77.3'],
    ['di dasar margin', lines(20) + table(`${MARGIN} tblpX=1 tblpYSpec=bottom`, 4) + few + z,
      'a1@1,77.7,323.4 a3@1,77.7,347.4 a4@2,77.7,54.9 s1kata@2,231.5,54.4 s12kata@2,231.5,65.9 z@2,72.0,77.3',
      'a1@1,72.0,323.4 a3@1,72.0,347.4 a4@2,72.0,54.9 s1kata@2,225.9,54.4 s12kata@2,225.9,65.9 z@2,72.0,77.3'],
    ['yang naik dari teksnya', lines(20) + table(`${TEXT} tblpX=1 tblpY=-2000`, 4) + few + z,
      'a1@2,77.7,9.8 a4@2,77.7,45.9 s1kata@2,231.5,54.4 s12kata@2,72.0,65.9 z@2,72.0,77.3',
      'a1@2,72.0,9.8 a4@2,72.0,45.9 s1kata@2,225.9,54.4 s12kata@2,72.0,65.9 z@2,72.0,77.3'],
    ['beserta "Keep with next" di atasnya', lines(19) + set('k', 2, '<w:keepNext/>') + table(LOW, 4) + few + z,
      'k1kata@2,72.0,54.4 s1kata@2,231.5,65.9 a1@2,77.7,69.9 s12kata@2,231.5,77.3 z@2,231.5,88.8 a4@2,77.7,105.9',
      'a1@1,72.0,69.9 a3@1,72.0,93.9 k1kata@1,72.0,307.4 a4@2,72.0,54.9 s1kata@2,225.9,54.4 s12kata@2,225.9,65.9 z@2,72.0,77.3'],
    ['dua yang seletak dihitung bersama', lines(19) + table(LOW, 3) + table(LOW, 3, { name: 'e' }) + few + z,
      's1kata@2,72.0,54.4 z@2,231.5,65.9 a1@2,77.7,69.9 a3@2,77.7,93.9 e1@2,77.7,105.9 e3@2,77.7,129.9',
      'a1@1,72.0,69.9 a3@1,72.0,93.9 e1@1,72.0,105.9 e2@2,72.0,54.9 s1kata@2,225.9,54.4 e3@2,72.0,66.9 s12kata@2,225.9,65.9 z@2,225.9,77.3'],
    ['dengan baris utuh yang tidak muat', lines(18) + stacked(LOW, [1, 5], '', '<w:cantSplit/>') + few + z,
      's1kata@2,72.0,54.4 z@2,231.5,65.9 a1@2,77.7,69.9 a6@2,77.7,127.8',
      'a1@1,72.0,69.9 a2@2,72.0,54.9 s1kata@2,225.9,54.4 s12kata@2,225.9,65.9 z@2,225.9,77.3 a6@2,72.0,100.8'],
    ['dengan baris pertama yang tidak muat', lines(22) + stacked(LOW, [3, 1], '', '<w:cantSplit/>') + few + z,
      's1kata@2,72.0,54.4 z@2,231.5,65.9 a1@2,77.7,69.9 a4@2,77.7,104.8',
      'a1@1,72.0,69.9 a3@1,72.0,92.8 a4@2,72.0,54.9 s1kata@2,225.9,54.4 s12kata@2,225.9,65.9 z@2,72.0,77.3'],
    ['yang lebih tinggi dari halaman', lines(3) + table(LOW, 30) + few + z,
      'a1@2,77.7,69.9 a24@2,77.7,345.8 a25@3,77.7,54.9 s1kata@3,231.5,54.4 s12kata@3,231.5,65.9 z@3,231.5,77.3 a30@3,77.7,114.9',
      'a1@1,72.0,69.9 a19@1,72.0,285.8 a20@2,72.0,54.9 s1kata@2,225.9,54.4 s12kata@2,225.9,65.9 z@2,225.9,77.3 a30@2,72.0,174.9'],
    ['dengan letak di atas tepi kertas', table(`${PAGE} tblpX=1440 tblpY=-600`, 2) + few + z,
      'a1@1,77.7,9.8 a2@1,77.7,21.8 s1kata@1,72.0,88.8 z@1,72.0,100.3',
      'a1@1,72.0,9.8 a2@1,72.0,21.8 s1kata@1,72.0,88.8 z@1,72.0,100.3'],
    ['dengan baris judul yang lebih tinggi dari halaman', lines(3) + stacked(LOW, [29, 2], heading) + few + z,
      'a1@2,77.7,69.9 a25@2,77.7,345.8 a26@3,77.7,54.9 s1kata@3,231.5,54.4 s12kata@3,231.5,65.9 z@3,231.5,77.3 a31@3,77.7,112.8',
      'a1@1,72.0,69.9 a29@1,72.0,391.9 a30@2,72.0,54.9 s1kata@2,225.9,54.4 a31@2,72.0,66.4 s12kata@2,225.9,65.9 z@2,225.9,77.3'],
    ['yang diletakkan dari teks, baris judulnya lebih tinggi dari halaman', lines(3) + stacked(`${TEXT} tblpX=1 tblpY=300`, [34, 2], heading) + few + z,
      'a1@2,77.7,69.9 a25@2,77.7,345.9 a26@3,77.7,54.9 s1kata@3,231.5,54.4 s12kata@3,231.5,65.9 z@3,231.5,77.3 a36@3,77.7,170.3',
      'a1@2,72.0,17.9 a34@2,72.0,397.4 a35@3,72.0,54.9 s1kata@3,225.9,54.4 a36@3,72.0,66.4 s12kata@3,225.9,65.9 z@3,225.9,77.3'],
    ['biasa dengan baris judul yang lebih tinggi dari halaman', lines(3) + stacked('', [29, 2], heading) + few + z,
      'a1@2,77.7,54.9 a26@2,77.7,342.5 a27@3,77.7,54.9 a31@3,77.7,101.3 s1kata@3,72.0,113.3 z@3,72.0,124.8',
      'a1@2,72.0,54.9 a29@2,72.0,376.9 a30@3,72.0,54.9 a31@3,72.0,66.4 s1kata@3,72.0,78.4 z@3,72.0,89.9'],
  ];
  const chrome = [
    ['di kepala halaman tidak mendorong isi', table(`${PAGE} tblpX=3000 tblpY=500`, 2) + p('kepala'), '',
      'a1@1,155.7,34.8 kepala@1,72.0,24.4 atas1@1,72.0,65.9 s1kata@1,72.0,88.9 s17kata@1,72.0,100.4 s31kata@1,72.0,111.9'],
    ['di kepala halaman, isi mengalir di sampingnya', table(`${PAGE} tblpX=1000 tblpY=1500`, 3) + p('kepala'), '',
      'a1@1,55.6,84.9 kepala@1,72.0,24.4 atas1@1,72.0,65.9 atas2@1,209.4,77.3 s1kata@1,209.4,88.9 s13kata@1,209.4,100.4 s23kata@1,209.4,111.9 s33kata@1,72.0,123.4'],
    ['di kaki halaman, naik sampai muat di halaman', '', table(`${TEXT} tblpX=1 tblpY=1`, 5) + p('kaki'),
      'a1@1,77.7,349.5 a5@1,77.7,397.5 kaki@1,231.5,383.0 atas1@1,72.0,65.9 s1kata@1,72.0,88.9 s17kata@1,72.0,100.4 s31kata@1,72.0,111.9'],
  ];

  const loadFont = async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
  const pagesOf = async (docx) => {
    const bytes = await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), { loadFont });
    const pdf = await pdfjs.getDocument({ data: bytes, verbosity: 0 }).promise;
    return Promise.all(Array.from({ length: pdf.numPages }, async (_, index) => (await (await pdf.getPage(index + 1)).getTextContent()).items.filter((item) => item.str.trim())));
  };
  const textOf = async (docx) => (await pagesOf(docx)).flat().map((item) => item.str).join('');
  /** Every page's words, y downwards: the first of each run of text. */
  const read = async (docx) =>
    (await pagesOf(docx)).map((items) => {
      const found = new Map();
      for (const { str, transform } of items) {
        const name = str.trim().split(' ')[0];
        if (!found.has(name)) found.set(name, [transform[4], 400 - transform[5]]);
      }
      return found;
    });
  /** The pages of each case: every one starts with its number. */
  const grouped = (pages) => {
    const groups = [];
    for (const page of pages) {
      if ([...page.keys()].some((name) => /^U\d+$/.test(name))) groups.push([]);
      groups[groups.length - 1].push(page);
    }
    return groups;
  };
  const checkPlaces = (label, pages, expected) => {
    const shown = expected.split(' ').map((entry) => {
      const [name, at] = entry.split('@');
      const [page, x, y] = at.split(',').map(Number);
      const found = pages?.[page - 1]?.get(name);
      return found && Math.abs(found[0] - x) <= 0.6 && Math.abs(found[1] - y) <= 0.6 ? '' : `${entry} -> ${found?.map((value) => value.toFixed(1)) ?? 'tidak ada'}`;
    });
    checkThat(label, shown.every((entry) => entry === ''), shown.filter(Boolean).join('; '));
  };

  const opened = (list) => list.map(([, body], index) => p(`U${index + 1}`, index > 0 ? '<w:pageBreakBefore/>' : '') + p('atas1') + p('atas2') + body).join('');
  for (const [mode, name, column] of [[15, 'Word 2013+', 2], [14, 'Word 2010', 3]]) {
    const list = cases.filter((entry) => entry[column]);
    const pages = grouped(await read(documentOf(opened(list), mode)));
    list.forEach((entry, index) => checkPlaces(`tabel mengambang (${name}): ${entry[0]}`, pages[index], entry[column]));
    const others = grouped(await read(documentOf(opened(alongside), mode)));
    alongside.forEach((entry, index) => checkPlaces(`di samping objek (${name}): ${entry[0]}`, others[index], entry[column]));
    const lower = grouped(await read(documentOf(opened(low), mode)));
    low.forEach((entry, index) => checkPlaces(`tabel di dekat kaki halaman (${name}): ${entry[0]}`, lower[index], entry[column]));
  }
  // Nothing gets lost where a floating table in a cell, text before and after it, and the page's end meet.
  const upright = 'vertAnchor=text horzAnchor=text tblpX=273 tblpYSpec=top';
  const narrow = (count) => table(upright, 0, { width: 1500, cells: Array.from({ length: count }, (_, index) => [words(`n${index}q`, 3), words(`m${index}q`, 5)]) });
  const crowded = table(`${TEXT} tblpX=1895 tblpY=3685`, 0, { width: 4500, cells: [[words('u', 12), words('v', 6)], [words('w', 3) + narrow(3) + words('x', 9), words('y', 5)], [narrow(1) + narrow(2) + words('z', 40), p('z')]] }) + s;
  for (const mode of [15, 14]) {
    const letters = (text) => text.replace(/\s/g, '').length;
    const found = letters(await textOf(documentOf(crowded, mode)));
    const meant = letters([...crowded.matchAll(/<w:t [^>]*>([^<]*)/g)].map(([, text]) => text).join(''));
    check(`tabel mengambang di sel yang terbelah tidak menghilangkan teks (mode ${mode})`, found, meant);
  }
  for (const [label, header, footer, expected] of chrome) {
    checkPlaces(`tabel mengambang ${label}`, await read(documentOf(opened([['', s]]), 15, header, footer)), expected);
  }
}

/* ==================================== Word -> PDF: equations and tables in detail */
console.log('\nWord -> PDF — jarak di rumus, tabel mengambang, tab');
{
  const { zipSync, strToU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { convertDocxToPdf } = await import('../lib/office/docx-to-pdf/index.ts');

  const xmlns = [
    ['w', 'wordprocessingml/2006/main'], ['m', 'officeDocument/2006/math'], ['r', 'officeDocument/2006/relationships'],
    ['wp', 'drawingml/2006/wordprocessingDrawing'], ['a', 'drawingml/2006/main'], ['pic', 'drawingml/2006/picture'],
  ].map(([prefix, path]) => `xmlns:${prefix}="http://schemas.openxmlformats.org/${path}"`).join(' ');
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const packed = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const dot = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64'));

  /** A document Word opens too: all expected values below are Word's own, read from its PDF export of these very documents. */
  const documentOf = (body, eastAsian = '') => zipSync({
    '[Content_Types].xml': strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="${packed}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${packed}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${packed}.settings+xml"/></Types>`),
    '_rels/.rels': strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s" Type="${rel}/styles" Target="styles.xml"/><Relationship Id="t" Type="${rel}/settings" Target="settings.xml"/><Relationship Id="g" Type="${rel}/image" Target="g.png"/></Relationships>`),
    'word/styles.xml': strToU8(`<w:styles ${xmlns}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"${eastAsian}/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults></w:styles>`),
    'word/settings.xml': strToU8(`<w:settings ${xmlns}><m:mathPr><m:mathFont m:val="Cambria Math"/><m:defJc m:val="centerGroup"/></m:mathPr><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`),
    'word/g.png': dot,
    'word/document.xml': strToU8(`<w:document ${xmlns}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`),
  });
  const words = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const p = (content = '', props = '', first = '') => `<w:p><w:pPr>${first}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>${props}</w:pPr>${content}</w:p>`;
  const onNewPage = '<w:pageBreakBefore/>';

  const r = (text) => `<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/></w:rPr><m:t xml:space="preserve">${text}</m:t></m:r>`;
  const part = (name, content) => `<m:${name}>${content.startsWith('<') ? content : r(content)}</m:${name}>`;
  const sub = (base, low) => `<m:sSub>${part('e', base)}${part('sub', low)}</m:sSub>`;
  const sup = (base, high) => `<m:sSup>${part('e', base)}${part('sup', high)}</m:sSup>`;
  const over = (top, bottom) => `<m:f>${part('num', top)}${part('den', bottom)}</m:f>`;
  const fence = (content, open = '(', close = ')') => `<m:d><m:dPr><m:begChr m:val="${open}"/><m:endChr m:val="${close}"/></m:dPr>${part('e', content)}</m:d>`;
  const sum = (content) => `<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>${part('sub', 'i=1')}${part('sup', 'n')}${part('e', content)}</m:nary>`;
  const hat = (content) => `<m:acc><m:accPr><m:chr m:val="̂"/></m:accPr>${part('e', content)}</m:acc>`;
  const rows = (...cells) => `<m:m>${cells.map((cell) => `<m:mr>${part('e', cell)}</m:mr>`).join('')}</m:m>`;
  const eq = (content) => `<m:oMath>${content.startsWith('<') ? content : r(content)}</m:oMath>`;

  const formulas = {
    'V_2': sub('V', '2'), 'D_n+i': sub('D', 'n+i'), 'f^2': sup('f', '2'), 'f(x)': r('f') + fence('x'), 'N+1': r('N+1'),
    'a,b': r('a,b'), '0,5': r('0,5'), 'x, y': r('x, y'), 'x,   y': r('x,   y'), 'x = y': r('x = y'), 'a: b': r('a: b'),
    'x·a/b·y': r('x') + over('a', 'b') + r('y'), '2∑x': r('2') + sum('x'), '((x))': fence(fence('x')), 'x(a/b)y': r('x') + fence(over('a', 'b')) + r('y'),
    'ŷ_i': hat(sub('y', 'i')), 'topi pecahan': hat(over('1', '2')),
  };
  const formulaBody = Object.values(formulas).map((content) => p(eq(r('7') + content + r('8')))).join('');
  const rowsBody = [rows('x', 'x'), rows(sub('D', 't'), 'x'), rows('x', over('1', '2'))].map((content) => p(eq(r('7') + content + r('8')))).join('');

  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('');
  const table = (width, content, { float = '', cell = '' } = {}) =>
    `<w:tbl><w:tblPr>${float}<w:tblW w:w="${width}" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid>${content.map((text) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${cell}</w:tcPr>${text}</w:tc></w:tr>`).join('')}</w:tbl>`;
  const floating = '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="470"/>';
  const emu = (points) => Math.round(points * 12700);
  const picture = (w, h) => `<wp:docPr id="1" name="g"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="g"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="g"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
  const inline = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${emu(60)}" cy="${emu(30)}"/><wp:effectExtent l="${emu(10)}" t="${emu(20)}" r="${emu(30)}" b="${emu(15)}"/>${picture(60, 30)}</wp:inline></w:drawing></w:r>`;
  const tight = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${emu(-10)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${emu(30)}</wp:posOffset></wp:positionV><wp:extent cx="${emu(480)}" cy="${emu(100)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>${picture(480, 100)}</wp:anchor></w:drawing></w:r>`;
  const entry = (text) => p(words(text) + '<w:r><w:tab/></w:r>' + words('96'), '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8000"/></w:tabs><w:ind w:left="600" w:right="1026" w:hanging="600"/>');

  const pages = [
    p(words('awal'), '', onNewPage) + table(9000, [p(words('sel')), p(words('sel'))], { float: floating }) + ['satu', 'dua', 'tiga'].map((text) => p(words(text))).join(''),
    p(words('awal'), '', onNewPage) + table(4000, [p(words('sel')), p(words('sel'))], { float: floating }) + p(words('kata '.repeat(60).trim())),
    p(words('awal'), '', onNewPage) + Array.from({ length: 49 }, () => p(words('isi'))).join('') + table(9000, Array(6).fill(p(words('sel'))), { float: floating }) + ['satu', 'dua', 'tiga'].map((text) => p(words(text))).join(''),
    p(words('awal'), '', onNewPage) + ['nama nama', `${'nama '.repeat(13)}iiiiii`, `${'nama '.repeat(13)}iiiiiiiiiiii`].map(entry).join('') + p(words('akhir')),
    p(words('awal'), '', onNewPage) + table(4000, [p(words('sel')) + p('', '<w:rPr><w:sz w:val="2"/></w:rPr>')], { cell: '<w:hideMark/>' }) + p(words('akhir')),
    p(words('a') + inline + words('b'), '', onNewPage) + p(words('akhir')),
    p(tight + words('awal'), '', onNewPage) + p() + p(words('akhir')),
  ].join('').replace(onNewPage, '');

  const both = (right) => `<w:jc w:val="both"/><w:ind w:right="${right}"/>`;
  const filler = ' kata mimimimimimimimimimimimimimimimimimimimi mama';
  const edges = p(words('panjang kata mama nama(') + eq('x') + words(')nana mana' + filler), both(3900)) + p(words('panjang kata mama nama ') + eq('x') + words(' nana mana' + filler), both(3900));
  const choice = [3151, 3223].map((right) => p(words(`${'nama '.repeat(10)}a mimimimimimimimi nama`), both(right))).join('');

  /** Every page's text, y downwards, and its lines from top to bottom. */
  const typeset = async (docx) => {
    const bytes = await convertDocxToPdf(docx.buffer.slice(docx.byteOffset, docx.byteOffset + docx.byteLength), {
      loadFont: async (file) => new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url))),
    });
    const pdf = await pdfjs.getDocument({ data: bytes, verbosity: 0 }).promise;
    const out = [];
    for (let number = 1; number <= pdf.numPages; number++) {
      const items = (await (await pdf.getPage(number)).getTextContent()).items
        .filter((item) => item.str?.trim())
        .map((item) => ({ text: item.str.trim(), x: item.transform[4], y: 841.9 - item.transform[5], right: item.transform[4] + item.width }));
      const lines = [];
      for (const item of items) {
        const line = lines.find((other) => Math.abs(other.y - item.y) < 2);
        if (line) line.items.push(item);
        else lines.push({ y: item.y, items: [item] });
      }
      for (const line of lines) {
        line.items.sort((a, b) => a.x - b.x);
        line.x = line.items[0].x;
        line.text = line.items.map((item) => item.text).join(' ');
      }
      lines.sort((a, b) => a.y - b.y);
      out.push({ items, lines, y: (text) => lines.find((line) => line.text === text)?.y });
    }
    return out;
  };
  const near = (value, target, slack = 0.3) => value !== undefined && Math.abs(value - target) <= slack;
  const nearAll = (values, targets, slack) => values.length === targets.length && targets.every((target, index) => near(values[index], target, slack));
  const shown = (page) => JSON.stringify(page?.lines.map((line) => [Math.round(line.x * 10) / 10, Math.round(line.y * 10) / 10, line.text.slice(0, 20)]));

  // Each formula stands centred between a 7 and an 8: where the 7 starts tells its width.
  const [formulaPage] = await typeset(documentOf(formulaBody + rowsBody));
  const sevens = formulaPage.items.filter((item) => item.text.startsWith('7'));
  const widths = sevens.map((item) => 2 * (595.3 / 2 - item.x) - 6.65);
  const inWord = [18, 29.88, 19.44, 30.48, 36.6, 24.6, 22.44, 24.6, 30.48, 41.06, 25.92, 31.08, 42.02, 34.34, 42.86, 15.72, 17.28];
  const off = (...names) => {
    const all = Object.keys(formulas);
    return names.map((name) => [name, widths[all.indexOf(name)] - inWord[all.indexOf(name)]]).filter(([, error]) => !(Math.abs(error) <= 0.3));
  };
  checkThat('indeks dan pangkat merapat ke lekuk hurufnya', off('V_2', 'D_n+i', 'f^2').length === 0, JSON.stringify(off('V_2', 'D_n+i', 'f^2')));
  checkThat('huruf miring memberi jarak ke kurung dan tanda', off('f(x)', 'N+1').length === 0, JSON.stringify(off('f(x)', 'N+1')));
  checkThat('koma daftar berjarak, koma desimal tidak; spasi yang diketik tidak dihitung dua kali', off('a,b', '0,5', 'x, y', 'x,   y', 'x = y', 'a: b').length === 0, JSON.stringify(off('a,b', '0,5', 'x, y', 'x,   y', 'x = y', 'a: b')));
  checkThat('pecahan, jumlah, dan kurung besar tidak menempel ke tetangganya', off('x·a/b·y', '2∑x', 'x(a/b)y').length === 0, JSON.stringify(off('x·a/b·y', '2∑x', 'x(a/b)y')));
  checkThat('kurung di dalam kurung yang sama: yang luar lebih besar', off('((x))').length === 0, JSON.stringify(off('((x))')));
  checkThat('tanda topi: i di bawahnya tanpa titik, pecahan tetap berjarak', off('ŷ_i', 'topi pecahan').length === 0 && formulaPage.items.some((item) => item.text === 'ı'), JSON.stringify(off('ŷ_i', 'topi pecahan')));

  const rise = (index, ...texts) => {
    const base = sevens[Object.keys(formulas).length + index];
    const next = sevens[Object.keys(formulas).length + index + 1];
    const from = formulaPage.items.indexOf(base);
    const cell = formulaPage.items.slice(from + 1, next ? formulaPage.items.indexOf(next) : undefined);
    return texts.flatMap((text) => cell.filter((item) => item.text === text).map((item) => base.y - item.y));
  };
  checkThat('baris matriks berjarak satu baris, dipusatkan menurut isinya', nearAll(rise(0, 'x'), [7.68, -6.36]) && nearAll(rise(1, 'D', 'x'), [6.48, -7.56]) && nearAll(rise(2, 'x', '1', '2'), [15.12, 3.12, -14.04]), JSON.stringify([rise(0, 'x'), rise(1, 'D', 'x'), rise(2, 'x', '1', '2')]));

  const [above, beside, before, moved, tabs, mark, drawn, wrapped] = await typeset(documentOf(pages));
  checkThat('paragraf sesudah tabel mengambang mengisi tempat di atasnya', near(above.y('satu'), 97) && near(above.y('dua'), 149.5) && near(above.y('tiga'), 163.3), shown(above));
  checkThat('paragraf mengalir di samping tabel mengambang yang sempit', nearAll(beside.lines.filter((line) => line.text.startsWith('kata')).map((line) => line.x), [72, 281.6, 281.6, 281.6, 72], 1), shown(beside));
  checkThat('tabel mengambang yang pindah halaman membawa jaraknya', !before.y('satu') && near(moved?.y('satu'), 83.2) && near(moved?.y('dua'), 193) && near(moved?.lines[1]?.y, 107.2), shown(moved));
  const numbers = tabs.items.filter((item) => item.text.endsWith('96'));
  checkThat('nomor di tab kanan boleh memakai indentasi kanan; bila tak muat, katanya yang turun', nearAll(numbers.map((item) => item.right), [472.1, 480.9, 472.1], 0.5) && near(tabs.y('akhir'), 152.2), JSON.stringify([numbers, shown(tabs)]));
  checkThat('penanda sel yang disembunyikan tidak menambah tinggi baris', near(mark.y('akhir'), 111.7), shown(mark));
  checkThat('gambar di dalam baris membawa ruang bayangannya', near(drawn.lines[0].y, 137.1) && near(drawn.y('akhir'), 150.7), shown(drawn));
  checkThat('teks melewati gambar berbungkus rapat selangkah demi selangkah', near(wrapped.y('akhir'), 221.2), shown(wrapped));

  const [plain] = await typeset(documentOf(edges + choice));
  const [eastern] = await typeset(documentOf(edges, ' w:eastAsiaTheme="minorEastAsia"'));
  const xOf = (page) => page.items.filter((item) => item.text === 'x').map((item) => item.x);
  checkThat('rata kiri-kanan: tepi rumus ikut melebar di dokumen berhuruf Asia Timur', nearAll(xOf(eastern), [224.09, 224.21]) && nearAll(xOf(plain), [225.05, 223.97]), JSON.stringify([xOf(eastern), xOf(plain)]));
  const [squeezed, stretched] = plain.lines.filter((line) => line.text.startsWith('nama nama'));
  checkThat('spasi dirapatkan hanya bila itu lebih baik daripada merenggangkannya', / a$/.test(squeezed?.text) && / nama$/.test(stretched?.text), shown(plain));
}

/* =================================================== PDF -> Word: rotated */
console.log('\nPDF -> Word — halaman terputar dan ukuran kertas campuran');
{
  const { createCanvas } = await import('@napi-rs/canvas');
  const docx = await import('docx');
  const { unzipSync, strFromU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { StandardFonts, degrees } = await import('pdf-lib');
  const { convertPdfToDocx } = await import('../lib/office/pdf-to-docx/index.ts');
  const { readPageContent, uprightRotation } = await import('../lib/pdf/page-content.ts');
  const { readRuledTables } = await import('../lib/office/pdf-to-docx/layout.ts');
  const { readSlideText } = await import('../lib/office/pdf-to-slides.ts');

  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  /** A page drawn as it is read, on paper that is turned or not. */
  const sheet = (width, height, turn, noted) => {
    const page = pdf.addPage(turn === 0 ? [width, height] : [height, width]);
    if (noted) page.setRotation(degrees(turn));
    const at = (x, y) => (turn === 90 ? [y, x] : turn === 270 ? [height - y, width - x] : [x, height - y]);
    return {
      page,
      text: (words, x, y, size = 11) => {
        const [px, py] = at(x, y);
        page.drawText(words, { x: px, y: py, size, font, rotate: degrees(turn) });
      },
      bar: (x0, y0, x1, y1) => {
        const [a, b] = at(x0, y0);
        const [c, d] = at(x1, y1);
        page.drawRectangle({ x: Math.min(a, c), y: Math.min(b, d), width: Math.abs(a - c), height: Math.abs(b - d) });
      },
    };
  };
  const upright = (n, titled) => {
    const { page, text } = sheet(595, 842, 0);
    text(titled, 72, 70, 14);
    text(`Isi halaman ${n} pada kertas tegak.`, 72, 130);
    text(`Halaman ${n} dari 6`, 250, 810, 9);
    return page;
  };
  const wide = (n, turn, noted) => {
    const { text, bar } = sheet(842, 595, turn, noted);
    text(`Lampiran nomor ${n} rekapitulasi pekerjaan`, 72, 130);
    for (const y of [150, 180, 210]) bar(72, y - 0.25, 772, y + 0.25);
    for (const x of [72, 422, 772]) bar(x - 0.25, 150, x + 0.25, 210);
    text(`Uraian ${n}`, 80, 170);
    text('Harga', 430, 170);
    text('Pipa', 80, 200);
    text('115.000', 430, 200);
    text(`Halaman ${n} dari 6`, 380, 570, 9);
  };
  upright(1, 'Tabel 4.1 Volume');
  upright(2, 'Tabel 4.7 Harga');
  wide(3, 90, true);
  wide(4, 270, true);
  wide(5, 90, false);
  upright(6, 'Tabel 5.2 Bobot').drawText('Label tegak', { x: 300, y: 400, size: 11, font, rotate: degrees(90) });

  const { promise } = pdfjs.getDocument({ data: await pdf.save(), verbosity: 0 });
  const loaded = await promise;
  const canvas = {
    create: (width, height) => createCanvas(width, height),
    encode: async (image, format) => new Uint8Array(await image.encode(format)),
  };
  const { document } = await convertPdfToDocx(loaded, [1, 2, 3, 4, 5, 6], { pdfjsOps: pdfjs.OPS, docx, canvas });
  const files = unzipSync(new Uint8Array(await docx.Packer.toBuffer(document)));
  const body = strFromU8(files['word/document.xml']);
  const words = [...body.matchAll(/<w:t[ >][^<]*/g)].map(([tag]) => tag.replace(/^[^>]*>/, ''));

  check('teks ketiga halaman mendatar terbawa', [3, 4, 5].map((n) => [`Lampiran nomor ${n} rekapitulasi pekerjaan`, `Uraian ${n}`].every((part) => words.includes(part))), [true, true, true]);
  check('sel tabelnya tetap sel tabel', (body.match(/<w:tc>/g) ?? []).length, 12);
  check('kertas tegak, mendatar, lalu tegak lagi', [...body.matchAll(/<w:pgSz[^>]*w:orient="(\w+)"/g)].map(([, way]) => way), ['portrait', 'landscape', 'portrait']);
  check('ukuran kertas mendatar benar', /<w:pgSz w:w="16840" w:h="11900" w:orient="landscape"/.test(body), true);
  check('nomor halaman berlanjut di tiap bagian', [...body.matchAll(/<w:pgNumType w:start="(\d+)"/g)].map(([, start]) => start), ['1', '3', '6']);
  const footers = Object.keys(files).filter((name) => /footer\d+\.xml$/.test(name)).map((name) => strFromU8(files[name]));
  checkThat('nomor di kaki halaman menghitung sendiri', footers.length > 0 && footers.every((xml) => /PAGE/.test(xml) && /dari 6/.test(xml) && !/Halaman \d/.test(xml)));
  check('judul bernomor di puncak halaman tidak disamakan', ['Tabel 4.1 Volume', 'Tabel 4.7 Harga', 'Tabel 5.2 Bobot'].every((title) => words.includes(title)), true);
  check('teks tegak di luar gambar dibawa sebagai gambar', Object.keys(files).filter((name) => /^word\/media\/.+/.test(name)).length, 1);

  for (const [n, name] of [[3, 'berpenanda putar'], [5, 'dicetak menyamping']]) {
    const page = await loaded.getPage(n);
    const ruled = readRuledTables(await readPageContent(page, pdfjs.OPS, await uprightRotation(page)));
    check(`Excel: tabel di halaman ${name}`, ruled?.tables[0].cells.map((cell) => cell.lines[0]?.segments[0].text), [`Uraian ${n}`, 'Harga', 'Pipa', '115.000']);
    const { body: lines } = await readSlideText(page, pdfjs.OPS);
    check(`PowerPoint: tabel di halaman ${name}`, lines.filter(({ kind }) => kind === 'row').map(({ text }) => text), [`Uraian ${n}\tHarga`, 'Pipa\t115.000']);
  }
}

/* ============================================= PDF -> Word: one page each */
console.log('\nPDF -> Word — setiap halaman tetap satu halaman');
{
  const { createCanvas } = await import('@napi-rs/canvas');
  const docx = await import('docx');
  const { unzipSync, strFromU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { StandardFonts, rgb } = await import('pdf-lib');
  const { convertPdfToDocx } = await import('../lib/office/pdf-to-docx/index.ts');
  const { readPageContent } = await import('../lib/pdf/page-content.ts');
  const { readRuledTables } = await import('../lib/office/pdf-to-docx/layout.ts');

  const black = rgb(0, 0, 0);
  const convert = async (...draws) => {
    const pdf = await PDFDocument.create();
    const font = await pdf.embedFont(StandardFonts.Helvetica);
    for (const draw of draws) {
      const page = pdf.addPage([595, 842]);
      draw({
        page,
        font,
        text: (words, x, y, color = black) => page.drawText(words, { x, y: 842 - y, size: 11, font, color }),
        bar: (x0, y0, x1, y1, color = black) => page.drawRectangle({ x: x0, y: 842 - y1, width: x1 - x0, height: y1 - y0, color }),
        box: (x0, y0, x1, y1) => page.drawRectangle({ x: x0, y: 842 - y1, width: x1 - x0, height: y1 - y0, borderColor: black, borderWidth: 1 }),
        // As Word draws it: the line and the head as one shape.
        longArrow: (x, y0, y1) => page.drawSvgPath(`M -0.5 0 L 0.5 0 L 0.5 ${y1 - y0 - 6} L 3 ${y1 - y0 - 6} L 0 ${y1 - y0} L -3 ${y1 - y0 - 6} L -0.5 ${y1 - y0 - 6} Z`, { x, y: 842 - y0, color: black }),
        arrow: (x, y) => page.drawSvgPath('M -3 -6 L 3 -6 L 0 0 Z', { x, y: 842 - y, color: black }),
      });
    }
    const loaded = await pdfjs.getDocument({ data: await pdf.save(), verbosity: 0 }).promise;
    const canvas = {
      create: (width, height) => createCanvas(width, height),
      encode: async (image, format) => new Uint8Array(await image.encode(format)),
    };
    const { document } = await convertPdfToDocx(loaded, draws.map((_, index) => index + 1), { pdfjsOps: pdfjs.OPS, docx, canvas });
    const files = unzipSync(new Uint8Array(await docx.Packer.toBuffer(document)));
    const xml = strFromU8(files['word/document.xml']);
    return {
      xml,
      files,
      loaded,
      tables: (xml.match(/<w:tbl>/g) ?? []).length,
      pictures: (xml.match(/<w:drawing>/g) ?? []).length,
      words: [...xml.matchAll(/<w:t[ >][^<]*/g)].map(([tag]) => tag.replace(/^[^>]*>/, '')).join(' '),
    };
  };

  const chart = ({ text, box, bar, arrow }) => {
    text('Alur pekerjaan ditunjukkan pada gambar berikut.', 72, 90);
    box(220, 120, 340, 150);
    text('Mulai', 262, 139);
    for (const [index, x] of [100, 220, 340].entries()) {
      box(x, 200, x + 100, 230);
      text(`Langkah ${index + 1}`, x + 20, 219);
      bar(x + 49.5, 175, x + 50.5, 195);
      arrow(x + 50, 200);
    }
    bar(150, 174.5, 390, 175.5);
    bar(279.5, 150, 280.5, 175);
    text('Gambar 1 Alur pekerjaan', 220, 260);
  };
  const flow = await convert(chart);
  check('bagan alir jadi satu gambar, bukan tabel', [flow.tables, flow.pictures], [0, 1]);
  checkThat('teks di luar bagan tetap teks, isinya tidak dobel', /Alur pekerjaan ditunjukkan/.test(flow.words) && /Gambar 1/.test(flow.words) && !/Langkah|Mulai/.test(flow.words), flow.words);
  const flowPage = await readPageContent(await flow.loaded.getPage(1), pdfjs.OPS);
  check('Excel: bagan alir tidak dibaca sebagai tabel', readRuledTables(flowPage)?.tables.length ?? 0, 0);

  const wordFlow = await convert(({ box, bar, longArrow, text }) => {
    for (const [index, x] of [100, 245, 390].entries()) {
      box(x, 160, x + 110, 210);
      text(`Langkah ${index + 1}`, x + 20, 188);
      longArrow(x + 55, 140, 160.5);
      bar(x + 54.75, 210, x + 55.25, 222);
    }
    bar(155, 139.75, 445, 140.25);
    bar(155, 221.75, 445, 222.25);
    longArrow(300, 222, 250);
    box(245, 250, 355, 290);
    text('Selesai', 275, 274);
  });
  check('bagan dengan panah gaya Word juga satu gambar', [wordFlow.tables, wordFlow.pictures], [0, 1]);

  const code = await convert(({ text, bar }) => {
    text('Keluaran program:', 72, 90);
    for (let row = 0; row < 3; row++) {
      for (const x of [72, 130, 188]) {
        bar(x, 110 + row * 14, x + 36, 124 + row * 14, rgb(0.2, 0.2, 0.2));
        text(`${row}.${x}`, x + 2, 121 + row * 14, rgb(1, 1, 1));
      }
    }
  });
  check('potongan berlatar gelap yang bersebelahan jadi satu gambar', code.pictures, 1);

  // The corner above the row labels is open, so half the top edge is missing.
  const grid = ({ text, box }) => {
    for (const x of [272, 372]) box(x, 100, x + 100, 125);
    for (const y of [125, 150]) for (const [x0, x1] of [[72, 272], [272, 372], [372, 472]]) box(x0, y, x1, y + 25);
    text('Volume', 280, 117);
    text('Harga', 380, 117);
    text('Semen', 80, 142);
    text('50', 280, 142);
    text('72.500', 380, 142);
    text('Pasir', 80, 167);
    text('15', 280, 167);
    text('310.000', 380, 167);
  };
  const table = await convert(grid);
  check('tabel dari kotak dengan pojok terbuka tetap tabel', [table.tables, table.pictures], [1, 0]);
  checkThat('tabel di ujung dokumen tidak memicu halaman kosong', /<\/w:tbl><w:p><w:pPr>(?:(?!<\/w:p>).)*w:line="\d{1,2}" w:lineRule="exact"/.test(table.xml), table.xml.slice(-700));

  // Word's "space between cells": every cell a box of its own, a frame around them all.
  const spaced = (gap, framed = true) => ({ text, box }) => {
    const [xs, widths] = [[72, 122, 322], [50, 200, 100]];
    text('Capaian per keluaran:', 72, 80);
    if (framed) box(72 - gap / 2, 100 - gap / 2, 422 + gap / 2, 175 + gap / 2);
    for (let row = 0; row < 3; row++) {
      for (const [column, x] of xs.entries()) {
        box(x + gap / 2, 100 + row * 25 + gap / 2, x + widths[column] - gap / 2, 125 + row * 25 - gap / 2);
        text(`Isi${row}${column}`, x + 8, 117 + row * 25);
      }
    }
    text('Sesudah tabel.', 72, 210);
  };
  for (const [gap, framed] of [[1.7, true], [1.7, false], [3, true], [6, true], [6, false]]) {
    const { tables, pictures, words, xml } = await convert(spaced(gap, framed));
    const once = [0, 1, 2].every((row) => [0, 1, 2].every((column) => words.split(`Isi${row}${column}`).length === 2));
    checkThat(`tabel berjarak antarsel ${gap} pt ${framed ? 'berbingkai' : 'tanpa bingkai'}: satu tabel, tanpa salinan gambar`, tables === 1 && pictures === 0 && once && (xml.match(/<w:tc>/g) ?? []).length === 9, `${tables} tabel, ${pictures} gambar, ${(xml.match(/<w:tc>/g) ?? []).length} sel: ${words}`);
  }
  // A form's boxes stand apart too, but not evenly.
  const form = await convert(({ text, box }) => {
    for (const [x0, y0, x1, y1] of [[72, 100, 172, 120], [178, 100, 300, 120], [72, 124, 140, 160], [147, 123, 300, 150]]) box(x0, y0, x1, y1);
    text('Formulir', 72, 80);
  });
  check('kotak formulir yang jaraknya tidak seragam bukan tabel', form.tables, 0);
  const spacedPage = await readPageContent(await (await convert(spaced(1.7))).loaded.getPage(1), pdfjs.OPS);
  check('Excel: tabel berjarak antarsel terbaca utuh', readRuledTables(spacedPage)?.tables.map(({ rowCount, columns }) => [rowCount, columns.length - 1]), [[3, 3]]);

  /* Footers: a cover and contents without one, then "Laporan | 1" … "Laporan | 12". */
  const subjects = ['Anggaran', 'Kinerja', 'Sanitasi', 'Air minum', 'Gedung', 'Kawasan', 'Risiko', 'Reviu', 'Kesimpulan', 'Lampiran', 'Absensi', 'Rekap'];
  const report = (place) => [
    ({ text }) => text('Laporan bulanan', 72, 300),
    ({ text }) => text('Daftar isi', 72, 90),
    ...subjects.map((subject, index) => ({ text, font }) => {
      text(`${subject} dibahas pada halaman ini sampai selesai, dengan kalimat yang cukup panjang.`, 72, 90);
      const words = `Laporan | ${index + 1}`;
      text(words, place(font.widthOfTextAtSize(words, 11)), 800);
    }),
  ];
  const footerOf = async (place) => {
    const { xml, files } = await convert(...report(place));
    const footers = Object.entries(files).filter(([name]) => /word\/footer\d+\.xml/.test(name)).map(([, data]) => strFromU8(data)).filter((part) => part.includes('Laporan'));
    return { xml, footers };
  };
  const rightEdge = 595 - 72;
  const ended = await footerOf((width) => rightEdge - width);
  checkThat('footer rata kanan tetap rata kanan, jadi nomor dua angka tidak patah', ended.footers.length === 1 && /<w:jc w:val="(right|end)"\/>/.test(ended.footers[0]), ended.footers.join('\n'));
  const middle = await footerOf((width) => (595 - width) / 2);
  checkThat('footer di tengah tetap di tengah', middle.footers.length === 1 && /<w:jc w:val="center"\/>/.test(middle.footers[0]), middle.footers.join('\n'));
  const begun = await footerOf(() => 72);
  checkThat('footer rata kiri boleh melewati tepi kanan, tidak patah', begun.footers.length === 1 && !/<w:jc /.test(begun.footers[0]) && /<w:ind [^>]*w:right="-\d+"/.test(begun.footers[0]), begun.footers.join('\n'));
  const parts = ended.xml.match(/<w:sectPr>.*?<\/w:sectPr>/g) ?? [];
  checkThat('sampul dan daftar isi tanpa footer jadi bagian sendiri, penomoran mulai dari 1 sesudahnya', parts.length === 2 && /<w:pgNumType w:start="1"\/>/.test(parts[1]), parts.join('\n'));

  /* A paragraph set past the right margin keeps the room it was set in. */
  const wide = await convert(({ page, font }) => {
    const line = (words, y, right) => {
      const parts = words.split(' ');
      const natural = parts.reduce((sum, word) => sum + font.widthOfTextAtSize(word, 11), 0);
      const space = right === undefined ? font.widthOfTextAtSize(' ', 11) : (right - 72 - natural) / (parts.length - 1);
      let x = 72;
      for (const word of parts) {
        page.drawText(word, { x, y: 842 - y, size: 11, font });
        x += font.widthOfTextAtSize(word, 11) + space;
      }
    };
    const words = 'Hasil pemantauan dan evaluasi internal yang dilakukan secara berkala menunjukkan capaian';
    for (let paragraph = 0; paragraph < 4; paragraph++) {
      for (let row = 0; row < 3; row++) line(words, 90 + paragraph * 60 + row * 14, 523);
      line('kinerja yang membaik.', 90 + paragraph * 60 + 42);
    }
    for (let row = 0; row < 3; row++) line(words, 340 + row * 14, 528);
    line('kinerja yang melebar.', 382);
  });
  const paragraphs = wide.xml.match(/<w:p>.*?<\/w:p>/g).filter((part) => part.includes('Hasil'));
  const rightIndents = paragraphs.map((part) => Number(/<w:ind [^>]*w:right="(-?\d+)"/.exec(part)?.[1] ?? 0) / 20);
  checkThat('paragraf yang melewati margin kanan mempertahankan lebarnya', rightIndents.length === 5 && rightIndents.slice(0, 4).every((value) => Math.abs(value) < 1) && Math.abs(rightIndents[4] + 5) < 0.6, rightIndents.join(' '));

  const gap = await convert(({ text }) => text('Halaman pertama.', 72, 90), () => {}, ({ text }) => text('Halaman ketiga.', 72, 90));
  check('halaman kosong di tengah tetap dihitung', (gap.xml.match(/<w:pageBreakBefore\/>|<w:br w:type="page"\/>/g) ?? []).length, 2);

  const tinted = await convert(({ text, font }) => {
    text('|', 72, 90, rgb(1, 1, 1));
    text('Lanjutan judul gambar', 72 + font.widthOfTextAtSize('|', 11), 90);
  });
  const colorOf = (words) => tinted.xml.split('<w:r>').find((run) => run.includes(words))?.match(/<w:color w:val="(\w+)"/)?.[1] ?? 'hitam';
  check('pengganjal putih tidak memutihkan teks sesudahnya', [colorOf('Lanjutan judul gambar'), colorOf('>|<')], ['hitam', 'FFFFFF']);
}

/* ============================================= PDF -> Word: justified text */
console.log('\nPDF -> Word — tepi kanan paragraf');
{
  const docx = await import('docx');
  const { unzipSync, strFromU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { StandardFonts } = await import('pdf-lib');
  const { convertPdfToDocx } = await import('../lib/office/pdf-to-docx/index.ts');

  const [LEFT, RIGHT, SIZE] = [72, 523, 12];
  const WORDS = 'Persediaan bahan baku suatu produk yang dimanufaktur harus direncanakan dengan tepat oleh perusahaan agar proses produksi berjalan secara efektif dan kontinu'.split(' ');
  /** Pages of justified text, set the way Word sets it: each word in its place. */
  const paper = async (pitch, draws) => {
    const pdf = await PDFDocument.create();
    const font = await pdf.embedFont(StandardFonts.TimesRoman);
    for (const draw of draws) {
      const page = pdf.addPage([595, 842]);
      const text = (words, x, y) => page.drawText(words, { x, y: 842 - y, size: SIZE, font });
      const paragraph = (y, count, { first = LEFT, left = LEFT, open = false } = {}) => {
        for (let line = 0, at = 0; line < count; line++, y += pitch) {
          const x0 = line === 0 ? first : left;
          const words = [];
          let used = 0;
          for (;;) {
            const width = font.widthOfTextAtSize(WORDS[at % WORDS.length], SIZE);
            if (used + width + words.length * 3 > RIGHT - x0) break;
            words.push(WORDS[at++ % WORDS.length]);
            used += width;
          }
          if (line === count - 1 && !open) text(words.slice(0, 3).join(' '), x0, y);
          else {
            const gap = (RIGHT - x0 - used) / (words.length - 1);
            let x = x0;
            for (const word of words) {
              text(word, x, y);
              x += font.widthOfTextAtSize(word, SIZE) + gap;
            }
          }
        }
        return y;
      };
      draw({ text, paragraph });
    }
    const loaded = await pdfjs.getDocument({ data: await pdf.save(), verbosity: 0 }).promise;
    const { document } = await convertPdfToDocx(loaded, draws.map((_, index) => index + 1), { pdfjsOps: pdfjs.OPS, docx, canvas: undefined });
    const xml = strFromU8(unzipSync(new Uint8Array(await docx.Packer.toBuffer(document)))['word/document.xml']);
    return {
      bottom: Number(/<w:pgMar[^>]*w:bottom="(\d+)"/.exec(xml)[1]) / 20,
      paragraphs: (xml.match(/<w:p>.*?<\/w:p>/g) ?? [])
        .map((p) => ({
          words: [...p.matchAll(/<w:t[ >][^<]*|<w:tab\/>/g)].map(([tag]) => (tag === '<w:tab/>' ? '\t' : tag.replace(/^[^>]*>/, ''))).join(''),
          align: /<w:jc w:val="(\w+)"/.exec(p)?.[1],
          hanging: Number(/w:hanging="(\d+)"/.exec(p)?.[1] ?? 0) / 20,
          line: Number(/w:line="(\d+)"/.exec(p)?.[1]) / 20,
          stretched: /<w:br\/>/.test(p),
        }))
        .filter(({ words }) => words),
    };
  };

  const double = await paper(27.6, [
    ({ paragraph }) => paragraph(paragraph(100, 5, { first: 108 }), 4, { first: 108 }),
    ({ paragraph }) => paragraph(100, 6, { first: 108 }),
  ]);
  check('spasi ganda: baris disambung jadi paragraf rata kiri-kanan', double.paragraphs.map(({ align, line }) => [align, line]), Array(3).fill(['both', 27.6]));

  const list = await paper(27.6, [
    ({ text, paragraph }) => {
      let y = 100;
      for (const n of [1, 2, 3]) {
        text(`${n}.`, LEFT, y);
        y = paragraph(y, 3, { first: 108, left: 108 });
      }
    },
  ]);
  check('butir bernomor dan lanjutannya jadi satu butir menggantung', list.paragraphs.map(({ words, align, hanging }) => [words.slice(0, 3), align, hanging]), [1, 2, 3].map((n) => [`${n}.\t`, 'both', 36]));

  const across = await paper(27.6, [
    ({ paragraph }) => paragraph(100, 8, { first: 108, open: true }),
    ({ paragraph }) => paragraph(paragraph(100, 3), 5, { first: 108 }),
  ]);
  check('baris terakhir halaman ikut rata bila paragrafnya berlanjut', across.paragraphs.map(({ stretched }) => stretched), [true, false, false]);

  const full = await paper(27.6, [({ paragraph }) => paragraph(100, 26, { first: 108, open: true }), ({ paragraph }) => paragraph(100, 3)]);
  checkThat('tanpa ruang untuk baris tambahan, halaman tidak dipaksa', !full.paragraphs[0].stretched && full.paragraphs.length === 2, JSON.stringify(full.paragraphs.map(({ stretched }) => stretched)));

  const contents = await paper(27.6, [
    ({ text, paragraph }) => {
      let y = 100;
      for (const title of ['Pendahuluan', 'Landasan teori', 'Hasil dan pembahasan']) {
        text(`${title} ${'.'.repeat(Math.floor((RIGHT - LEFT - 125) / 3))} 12`, LEFT, y);
        y += 27.6;
      }
      paragraph(y + 30, 6, { first: 108 });
    },
  ]);
  check('daftar isi berspasi ganda tidak disatukan', contents.paragraphs.length, 4);
}

/* ============================================== PDF -> Word: links */
console.log('\nPDF -> Word — tautan');
{
  const { createCanvas } = await import('@napi-rs/canvas');
  const docx = await import('docx');
  const { unzipSync, strFromU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { PDFName, PDFString, StandardFonts, degrees } = await import('pdf-lib');
  const { convertPdfToDocx } = await import('../lib/office/pdf-to-docx/index.ts');

  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const sheets = Array.from({ length: 4 }, () => pdf.addPage([595, 842]));
  const write = (sheet, words, x, y) => {
    sheet.drawText(words, { x, y: 842 - y, size: 11, font });
    return x + font.widthOfTextAtSize(words, 11);
  };
  const wide = (words) => font.widthOfTextAtSize(words, 11);
  /** A link over the line at `y`, and over more lines where there are more boxes. */
  const link = (sheet, boxes, target) => {
    const [x0, x1] = [Math.min(...boxes.map((box) => box[0])), Math.max(...boxes.map((box) => box[1]))];
    const ys = boxes.map((box) => 842 - box[2]);
    const quads = boxes.flatMap(([from, to, y]) => [from, 842 - y + 9, to, 842 - y + 9, from, 842 - y - 3, to, 842 - y - 3]);
    sheet.node.addAnnot(
      pdf.context.register(
        pdf.context.obj({
          Type: 'Annot',
          Subtype: 'Link',
          Rect: [x0, Math.min(...ys) - 3, x1, Math.max(...ys) + 9],
          ...(boxes.length > 1 && { QuadPoints: quads }),
          ...(typeof target === 'string' ? { A: { S: 'URI', URI: PDFString.of(target) } } : 'js' in target ? { A: { S: 'JavaScript', JS: PDFString.of(target.js) } } : { Dest: target.dest }),
        }),
      ),
    );
  };
  const at = (sheet, y) => ({ dest: [sheet.ref, PDFName.of('XYZ'), 72, 842 - y, 0] });
  const [one, two, three, four] = sheets;

  // One run of text, of which a link covers two words.
  const sentence = ['Lihat ', 'data resmi', ' untuk rincian lengkapnya.'];
  write(one, sentence.join(''), 72, 80);
  link(one, [[72 + wide(sentence[0]), 72 + wide(sentence[0] + sentence[1]), 80]], 'https://contoh.go.id/data?a=1&b=2');
  write(one, 'Pendahuluan ........................................ 2', 72, 120);
  link(one, [[72, 72 + wide('Pendahuluan ........................................ 2'), 120]], at(two, 290));
  write(one, 'Lampiran di luar berkas', 72, 160);
  link(one, [[72, 72 + wide('Lampiran di luar berkas'), 160]], at(four, 100));
  write(one, 'Jalankan skrip', 72, 200);
  link(one, [[72, 72 + wide('Jalankan skrip'), 200]], { js: 'app.alert(1)' });
  write(one, 'Halaman ketiga', 72, 240);
  link(one, [[72, 72 + wide('Halaman ketiga'), 240]], { dest: [three.ref, PDFName.of('Fit')] });
  // Two lines of one paragraph, the link from the end of one into the next.
  const upper = write(one, 'Paragraf ini cukup panjang sampai ke tepi kanan halaman, lalu memuat satu ', 72, 300);
  const upperEnd = write(one, 'tautan yang', upper, 300);
  const lowerEnd = write(one, 'terpotong baris', 72, 314);
  write(one, ' dan selesai di sini.', lowerEnd, 314);
  link(one, [[upper, upperEnd, 300], [72, lowerEnd, 314]], 'mailto:info@contoh.go.id');
  // A table.
  for (const x of [72, 252, 432]) one.drawRectangle({ x: x - 0.25, y: 842 - 440, width: 0.5, height: 40 });
  for (const y of [400, 420, 440]) one.drawRectangle({ x: 72, y: 842 - y - 0.25, width: 360, height: 0.5 });
  ['Nama', 'Alamat', 'Dinas', 'Situs dinas'].forEach((words, index) => write(one, words, index % 2 ? 258 : 78, index < 2 ? 414 : 434));
  link(one, [[258, 258 + wide('Situs dinas'), 434]], 'https://contoh.go.id/dinas');

  write(two, 'Kalimat di atas judulnya.', 72, 100);
  write(two, 'Judul yang dituju', 72, 304);
  write(two, 'Isi di bawah judul itu.', 72, 340);
  write(three, 'Awal halaman ketiga.', 72, 100);
  // Read upright, the text of a page on its side; its link has to turn with it.
  three.drawText('Tegak setelah diputar', { x: 300, y: 300, size: 11, font, rotate: degrees(0) });
  three.node.addAnnot(pdf.context.register(pdf.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [300, 297, 300 + wide('Tegak setelah diputar'), 309], A: { S: 'URI', URI: PDFString.of('https://contoh.go.id/putar') } })));
  three.setRotation(degrees(90));
  write(four, 'Tidak ikut diubah.', 72, 100);

  const loaded = await pdfjs.getDocument({ data: await pdf.save(), verbosity: 0 }).promise;
  const canvas = {
    create: (width, height) => createCanvas(width, height),
    encode: async (image, format) => new Uint8Array(await image.encode(format)),
  };
  const { document } = await convertPdfToDocx(loaded, [1, 2, 3], { pdfjsOps: pdfjs.OPS, docx, canvas });
  const files = unzipSync(new Uint8Array(await docx.Packer.toBuffer(document)));
  const body = strFromU8(files['word/document.xml']);
  const relations = strFromU8(files['word/_rels/document.xml.rels']);
  const words = (xml) => [...xml.matchAll(/<w:t[ >][^<]*|<w:tab\/>/g)].map(([tag]) => (tag === '<w:tab/>' ? '\t' : tag.replace(/^[^>]*>/, ''))).join('');
  const attribute = (xml, name) => new RegExp(`${name}="([^"]*)"`).exec(xml)?.[1];
  const links = [...body.matchAll(/<w:hyperlink ([^>]*)>(.*?)<\/w:hyperlink>/g)].map(([, tag, inside]) => {
    const anchor = attribute(tag, 'w:anchor');
    if (!anchor) {
      const relation = relations.match(/<Relationship [^>]*>/g).find((item) => attribute(item, 'Id') === attribute(tag, 'r:id'));
      return [words(inside), attribute(relation, 'Target').replaceAll('&amp;', '&'), attribute(relation, 'TargetMode')];
    }
    const paragraph = (body.match(/<w:p>.*?<\/w:p>/g) ?? []).find((item) => item.includes(`w:name="${anchor}"`));
    return [words(inside), paragraph && words(paragraph)];
  });
  const led = (text) => links.find(([label]) => label === text)?.slice(1);

  check('tautan web hanya di kata-katanya', led('data resmi'), ['https://contoh.go.id/data?a=1&b=2', 'External']);
  checkThat('kalimat di sekitarnya tetap utuh', (body.match(/<w:p>.*?<\/w:p>/g) ?? []).some((p) => words(p) === sentence.join('')));
  check('entri daftar isi menuju judulnya, bersama nomor halamannya', led('Pendahuluan\t2'), ['Judul yang dituju']);
  check('tujuan sehalaman penuh menuju awal halamannya', led('Halaman ketiga')?.length, 1);
  check('tautan yang terpotong baris tetap satu', led('tautan yang terpotong baris'), ['mailto:info@contoh.go.id', 'External']);
  check('tautan di dalam sel tabel ikut', led('Situs dinas'), ['https://contoh.go.id/dinas', 'External']);
  check('tautan di halaman yang diputar tetap di teksnya', led('Tegak setelah diputar'), ['https://contoh.go.id/putar', 'External']);
  check('tujuan yang tidak ikut diubah dan skrip ditinggalkan', [led('Lampiran di luar berkas'), led('Jalankan skrip'), links.length], [undefined, undefined, 6]);
  checkThat('teksnya tetap ada', words(body).includes('Lampiran di luar berkas') && words(body).includes('Jalankan skrip'));
  const starts = [...body.matchAll(/<w:bookmarkStart [^>]*>/g)].map(([tag]) => attribute(tag, 'w:id'));
  check('tiap penanda tujuan bernomor sendiri', [starts.length, new Set(starts).size], [2, 2]);
}

/* ================================================== PDF -> Word: formulas */
console.log('\nPDF -> Word — rumus');
{
  const { createCanvas } = await import('@napi-rs/canvas');
  const docx = await import('docx');
  const { unzipSync, strFromU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { StandardFonts, rgb } = await import('pdf-lib');
  const { convertPdfToDocx } = await import('../lib/office/pdf-to-docx/index.ts');

  const convert = async (draw) => {
    const pdf = await PDFDocument.create();
    const font = await pdf.embedFont(StandardFonts.TimesRoman);
    const symbol = await pdf.embedFont(StandardFonts.Symbol);
    const page = pdf.addPage([595, 842]);
    /** Writes and returns where it ends. */
    const text = (words, x, y, size = 12, face = font, color = rgb(0, 0, 0)) => {
      page.drawText(words, { x, y: 842 - y, size, font: face, color });
      return x + face.widthOfTextAtSize(words, size);
    };
    const bar = (x0, x1, y, thick = 0.8) => page.drawRectangle({ x: x0, y: 842 - y - thick / 2, width: x1 - x0, height: thick });
    draw({ text, bar, symbol, page });
    const loaded = await pdfjs.getDocument({ data: await pdf.save(), verbosity: 0 }).promise;
    const canvas = {
      create: (width, height) => createCanvas(width, height),
      encode: async (image, format) => new Uint8Array(await image.encode(format)),
    };
    const { document } = await convertPdfToDocx(loaded, [1], { pdfjsOps: pdfjs.OPS, docx, canvas });
    const xml = strFromU8(unzipSync(new Uint8Array(await docx.Packer.toBuffer(document)))['word/document.xml']);
    return (xml.match(/<w:p>.*?<\/w:p>/g) ?? [])
      .map((p) => ({
        xml: p,
        text: [...p.matchAll(/<w:r>.*?<\/w:r>/g)]
          .map(([run]) => {
            const words = [...run.matchAll(/<w:t[ >][^<]*|<w:tab\/>/g)].map(([tag]) => (tag === '<w:tab/>' ? '\t' : tag.replace(/^[^>]*>/, ''))).join('');
            if (run.includes('<w:drawing>')) return '[gambar]';
            const script = /<w:vertAlign w:val="(sub|super)script"/.exec(run)?.[1];
            return script ? `${script === 'sub' ? '_' : '^'}{${words}}` : words;
          })
          .join(''),
      }))
      .filter((p) => p.text);
  };
  const texts = (paragraphs) => paragraphs.map((p) => p.text);

  const scripts = await convert(({ text }) => {
    let x = text('Volume V', 72, 100);
    x = text('t-1', x, 102.4, 8);
    x = text(' dihitung dalam m', x, 100);
    x = text('3', x, 95.5, 8);
    text(' per bulan.', x, 100);
  });
  check('indeks bawah dan atas tetap di barisnya', texts(scripts), ['Volume V_{t-1} dihitung dalam m^{3} per bulan.']);

  const fraction = await convert(({ text, bar }) => {
    text('Biaya dihitung sebagai berikut.', 72, 100);
    const x = text('m = ', 280, 150);
    text('Q', x + 1, 143, 8.5);
    text('2', x + 2, 156, 8.5);
    bar(x, x + 8, 146.8);
    text('(2.6)', 495, 150);
    text('Dari persamaan itu diperoleh hasil.', 72, 200);
  });
  check('pecahan jadi satu gambar di barisnya, nomornya tetap teks', texts(fraction), ['Biaya dihitung sebagai berikut.', 'm = [gambar]\t(2.6)', 'Dari persamaan itu diperoleh hasil.']);
  const line = fraction[1].xml;
  checkThat('gambar rumus diturunkan ke garis dasar teks', /<w:position w:val="-\d+(\.\d+)?(pt)?"/.test(line), line.slice(0, 900));
  checkThat('ada ruang di bawah rumus agar tidak terpotong', Number(/w:after="(\d+)"/.exec(line)?.[1]) > 0, line.slice(0, 400));

  const sum = await convert(({ text, symbol }) => {
    let x = text('Keadaan ', 72, 100);
    x = text('\u2211', x, 100, 12, symbol);
    text('M', x, 95, 8);
    x = text('i=1', x, 103, 8);
    text(' menjadi titik berhenti.', x + 3, 100);
  });
  check('jumlah dengan batas atas dan bawah jadi gambar di dalam kalimat', texts(sum), ['Keadaan [gambar] menjadi titik berhenti.']);

  const legend = await convert(({ text }) => {
    for (const [index, [name, sub, meaning]] of [['O', 'pT', 'Biaya total'], ['f', '', 'Frekuensi'], ['N', 't', 'Banyak data']].entries()) {
      const y = 100 + index * 24;
      const x = text(name, 72, y);
      if (sub) text(sub, x, y + 2.4, 8);
      text(`: ${meaning}`, 102, y);
    }
  });
  check('keterangan lambang sejajar di satu kolom', texts(legend), ['O_{pT}\t: Biaya total', 'f\t: Frekuensi', 'N_{t}\t: Banyak data']);

  // Everything a fraction has but the formula around it.
  const grid = await convert(({ text, bar, page }) => {
    for (const y of [100, 125, 150]) bar(72, 272, y, 0.5);
    for (const x of [72, 172, 272]) page.drawRectangle({ x: x - 0.25, y: 842 - 150, width: 0.5, height: 50 });
    text('Semen', 80, 117);
    text('50', 180, 117);
    text('Pasir', 80, 142);
    text('15', 180, 142);
    const end = text('Catatan penting', 72, 200);
    bar(72, end, 201.5, 0.6);
    text('Baris di bawahnya.', 72, 214);
  });
  checkThat('garis tabel dan garis bawah tidak dianggap pecahan', !texts(grid).some((words) => words.includes('[gambar]')) && texts(grid).length === 6, JSON.stringify(texts(grid)));

  const filler = await convert(({ text }) => {
    let x = text(':', 72, 100);
    x = text('.', x, 100, 12, undefined, rgb(1, 1, 1));
    text('Jumlah periode simpan', x, 100);
  });
  checkThat('titik pengganjal putih tetap putih', /<w:color w:val="FFFFFF"\/>.*?<w:t[^>]*>\.</.test(filler[0].xml) && filler[0].text === ':.Jumlah periode simpan', filler[0].xml);
}

/* ==================================================== control characters */
{
  const { withoutControls } = await import('../lib/pdf/page-content.ts');
  check('karakter kendali yang merusak berkas Office dibuang', withoutControls('a\u0000b\u000Bc\td\uFFFFe'), 'abc\tde');
}

/* ======================================================== PDF -> PowerPoint */
console.log('\nPDF -> PowerPoint — mode teks');
{
  const PptxGenJS = (await import('pptxgenjs')).default;
  const { unzipSync, strFromU8 } = await import('fflate');
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { StandardFonts, TextRenderingMode, degrees, setTextRenderingMode } = await import('pdf-lib');
  const { readSlideText, addTextSlide } = await import('../lib/office/pdf-to-slides.ts');
  const H = 842;
  const SENTENCE = 'Pembangunan sarana air minum dilaksanakan bertahap sesuai kesiapan lahan dan dokumen perencanaan setempat.';

  const slideOf = async (paint) => {
    const pdf = await PDFDocument.create();
    const regular = await pdf.embedFont(StandardFonts.Helvetica);
    const heavy = await pdf.embedFont(StandardFonts.HelveticaBold);
    const page = pdf.addPage([595, H]);
    const text = (words, x, y, size = 11, bold = false) => page.drawText(words, { x, y: H - y, size, font: bold ? heavy : regular });
    /** Sets a paragraph line by line and returns where the next line would go. */
    const prose = (words, x, y, { width = 450, leading = 14, indent = 0 } = {}) => {
      let line = '';
      let left = x + indent;
      for (const word of words.split(' ')) {
        if (regular.widthOfTextAtSize(`${line} ${word}`, 11) > width - (left - x)) {
          text(line, left, y);
          [line, left, y] = [word, x, y + leading];
        } else line = line ? `${line} ${word}` : word;
      }
      text(line, left, y);
      return y + leading;
    };
    const bar = (x0, y0, x1, y1) => page.drawRectangle({ x: x0, y: H - y1, width: x1 - x0, height: y1 - y0 });
    paint({ page, text, prose, bar, regular });
    const { promise } = pdfjs.getDocument({ data: await pdf.save(), verbosity: 0 });
    return readSlideText(await (await promise).getPage(1), pdfjs.OPS);
  };
  const lines = ({ body }) => body.map(({ text, kind }) => `${kind}: ${text}`);

  const plain = await slideOf(({ text }) => {
    text('Judul halaman', 40, 200, 26);
    text('Isi contoh untuk uji slide.', 40, 300, 13);
  });
  check('judul besar terpisah dari satu baris isi', [plain.title, lines(plain)], ['Judul halaman', ['point: Isi contoh untuk uji slide.']]);

  const report = await slideOf(({ text, prose }) => {
    text('Laporan Kemajuan Pekerjaan', 72, 80, 20, true);
    text('Tahun Anggaran 2026', 72, 106, 20, true);
    let y = prose(`${SENTENCE} ${SENTENCE}`, 72, 150);
    text('Kendala', 72, y + 10, 11, true);
    text('•', 72, y + 28);
    text('Lahan belum bebas', 90, y + 28);
    text('1.', 72, y + 46);
    text('Rapat koordinasi', 90, y + 46);
    text('Halaman 3 dari 9', 260, 815, 9);
  });
  check('judul dua baris menyatu', report.title, 'Laporan Kemajuan Pekerjaan Tahun Anggaran 2026');
  check('alinea, subjudul, poin, dan nomor dikenali; nomor halaman dilewati', lines(report), [
    `point: ${SENTENCE} ${SENTENCE}`,
    'heading: Kendala',
    'point: Lahan belum bebas',
    'numbered: 1. Rapat koordinasi',
  ]);

  const doubled = await slideOf(({ prose }) => {
    const y = prose(`lanjutan ${SENTENCE} ${SENTENCE}`, 72, 80, { leading: 26 });
    prose(`Berikutnya ${SENTENCE} ${SENTENCE}`, 72, y, { leading: 26, indent: 36 });
  });
  check('spasi ganda: dua alinea utuh, tanpa judul palsu', [doubled.title, doubled.body.map(({ text }) => text)], [
    null,
    [`lanjutan ${SENTENCE} ${SENTENCE}`, `Berikutnya ${SENTENCE} ${SENTENCE}`],
  ]);

  const columns = await slideOf(({ text, prose }) => {
    text('Dua Kolom', 50, 60, 22, true);
    prose(`Kiri ${SENTENCE} ${SENTENCE}`, 50, 100, { width: 230 });
    prose(`Kanan ${SENTENCE} ${SENTENCE}`, 315, 100, { width: 230 });
  });
  check('kolom dibaca satu per satu', columns.body.map(({ text }) => text), [`Kiri ${SENTENCE} ${SENTENCE}`, `Kanan ${SENTENCE} ${SENTENCE}`]);

  const loose = await slideOf(({ text }) => {
    text('Daftar Harga', 72, 70, 18, true);
    [['Bahan', 'Volume', 'Harga'], ['Semen', '50', '72.500'], ['Pasir', '15', '310.000']].forEach((row, index) =>
      row.forEach((cell, column) => text(cell, 72 + column * 150, 110 + index * 20)),
    );
  });
  check('tabel tanpa garis dibaca per baris', lines(loose), ['row: Bahan\tVolume\tHarga', 'row: Semen\t50\t72.500', 'row: Pasir\t15\t310.000']);

  const ruled = await slideOf(({ text, bar }) => {
    for (const y of [100, 140, 180]) bar(72, y - 0.25, 372, y + 0.25);
    for (const x of [72, 172, 272, 372]) bar(x - 0.25, 100, x + 0.25, 180);
    text('Kebutuhan', 78, 116);
    text('kotor', 78, 130);
    text('8', 278, 116);
    text('Stok', 78, 156);
    text('4', 178, 156);
  });
  check('tabel bergaris: sel utuh dan sel kosong tetap di tempatnya', lines(ruled), ['row: Kebutuhan kotor\t\t8', 'row: Stok\t4']);

  const turned = await slideOf(({ page, regular }) => {
    page.setRotation(degrees(90));
    page.drawText('Lampiran Mendatar', { x: 60, y: 60, size: 24, font: regular, rotate: degrees(90) });
    page.drawText('Isi lampiran.', { x: 110, y: 60, size: 12, font: regular, rotate: degrees(90) });
  });
  check('halaman yang diputar tetap terbaca', [turned.title, lines(turned)], ['Lampiran Mendatar', ['point: Isi lampiran.']]);

  const hidden = await slideOf(({ page, text }) => {
    page.pushOperators(setTextRenderingMode(TextRenderingMode.Invisible));
    text('Hasil OCR', 72, 80, 20);
    text('Teks di balik gambar.', 72, 130);
  });
  check('lapisan teks OCR yang tak terlihat ikut terbawa', [hidden.title, lines(hidden)], ['Hasil OCR', ['point: Teks di balik gambar.']]);

  const deck = new PptxGenJS();
  deck.layout = 'LAYOUT_16x9';
  const many = Array.from({ length: 30 }, (_, index) => ({ text: `Alinea ${index + 1}. ${SENTENCE.repeat(4)}`, kind: 'point' }));
  addTextSlide(deck, { title: 'Padat', body: many }, 1);
  addTextSlide(deck, { title: null, body: [] }, 2);
  addTextSlide(deck, ruled, 3);
  const files = unzipSync(new Uint8Array(await deck.write({ outputType: 'nodebuffer' })));
  const slide = (n) => strFromU8(files[`ppt/slides/slide${n}.xml`]);
  checkThat('halaman padat: semua alinea masuk tanpa dipotong', many.every(({ text }) => slide(1).includes(text)));
  checkThat('halaman kosong diberi keterangan', slide(2).includes('Halaman 2 tidak memuat teks'));
  check('kolom tabel punya titik tab sendiri', (slide(3).match(/<a:tab /g) ?? []).length, 4);
}

/* ======================================================== PowerPoint -> PDF */
console.log('\nPowerPoint -> PDF — slide digambar seperti di PowerPoint');
{
  const PptxGenJS = (await import('pptxgenjs')).default;
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const { createCanvas } = await import('@napi-rs/canvas');
  const { convertPptxToPdf } = await import('../lib/office/pptx-to-pdf/index.ts');

  const swatch = createCanvas(60, 60);
  swatch.getContext('2d').fillStyle = '#d04020';
  swatch.getContext('2d').fillRect(0, 0, 60, 60);
  const png = (await swatch.encode('png')).toString('base64');

  const deck = new PptxGenJS();
  deck.layout = 'LAYOUT_WIDE';
  const first = deck.addSlide();
  first.background = { color: '1A3260' };
  first.addText('Judul Paparan', { x: 0.5, y: 0.5, w: 12, h: 1, fontFace: 'Arial', fontSize: 36, color: 'FFFFFF', align: 'center' });
  first.addText(
    [
      { text: 'Butir pertama', options: { bullet: true } },
      { text: 'Butir kedua', options: { bullet: true } },
    ],
    { x: 0.5, y: 2, w: 6, h: 2, fontFace: 'Arial', fontSize: 20, color: 'FFFFFF' },
  );
  first.addShape(deck.ShapeType.roundRect, { x: 7, y: 2, w: 3, h: 1.5, fill: { color: '4590B8' }, line: { color: 'FFFFFF', width: 1 } });
  first.addImage({ data: `image/png;base64,${png}`, x: 11, y: 2, w: 1.5, h: 1.5 });
  const second = deck.addSlide();
  second.addTable(
    [
      [{ text: 'Kolom A' }, { text: 'Kolom B' }],
      [{ text: 'Alpha' }, { text: 'Beta' }],
    ],
    { x: 1, y: 1, w: 8, fontFace: 'Calibri', fontSize: 14, border: { type: 'solid', pt: 1, color: '000000' } },
  );
  const pptx = await deck.write({ outputType: 'nodebuffer' });

  const loaded = [];
  const bytes = await convertPptxToPdf(pptx.buffer.slice(pptx.byteOffset, pptx.byteOffset + pptx.byteLength), {
    loadFont: async (file) => {
      loaded.push(file);
      return new Uint8Array(readFileSync(new URL(`../public/fonts/${file}`, import.meta.url)));
    },
  });
  const pdf = await pdfjs.getDocument({ data: new Uint8Array(bytes) }).promise;
  const page = await pdf.getPage(1);
  const viewport = page.getViewport({ scale: 1 });
  const text = async (n) => (await (await pdf.getPage(n)).getTextContent()).items.map((item) => item.str).join(' ');

  check('satu halaman per slide', pdf.numPages, 2);
  check('ukuran halaman mengikuti slide 16:9', [Math.round(viewport.width), Math.round(viewport.height)], [960, 540]);
  const slideText = await text(1);
  checkThat('judul dan poin terbawa', slideText.includes('Judul Paparan') && slideText.includes('Butir pertama') && slideText.includes('Butir kedua'), slideText);
  checkThat('isi tabel terbawa', /Kolom A/.test(await text(2)) && /Beta/.test(await text(2)));
  const raw = Buffer.from(bytes).toString('latin1');
  checkThat('gambar ikut tersisip', raw.includes('/Image'));
  checkThat('latar dan bentuk digambar sebagai vektor', (await page.getOperatorList()).fnArray.length > 20);
  checkThat('huruf pengganti bermetrik identik dipakai', loaded.includes('LiberationSans-Regular.ttf') && loaded.includes('Carlito-Regular.ttf'), loaded.join(', '));
}

console.log(
  failures === 0 ? '\nSemua pemeriksaan lolos.\n' : `\n${failures} pemeriksaan GAGAL.\n`,
);

process.exit(failures === 0 ? 0 : 1);
