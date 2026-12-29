<div align="center">

# NusaPDF

**Perkakas PDF yang memproses berkas di peramban Anda — bukan di server kami.**

[**Coba langsung → nusapdf.vercel.app**](https://nusapdf.vercel.app)

[![Lisensi: MIT](https://img.shields.io/badge/Lisensi-MIT-141413)](./LICENSE)
[![Next.js 16](https://img.shields.io/badge/Next.js-16-141413)](https://nextjs.org)
[![Region](https://img.shields.io/badge/Region-Singapura-CF4500)](https://vercel.com)

</div>

![Beranda NusaPDF: judul hero, tiga jaminan, dan konstelasi ikon alat](./docs/screenshot.png)

---

Gabungkan, pisahkan, kompres, dan konversi PDF — termasuk ke dan dari Word, PowerPoint, serta Excel — **tanpa berkas Anda pernah meninggalkan perangkat**. Untuk dokumen panjang, tanyakan saja isinya pada asisten AI.

**13 dari 14 alat berjalan sepenuhnya di peramban.** Hanya AI PDF yang mengunggah, dan itu dinyatakan terang-terangan sebelum berkas dikirim.

Klaimnya bisa Anda uji sendiri: buka **DevTools → Network**, lalu jalankan Merge atau Compress. Tidak ada satu pun permintaan yang membawa isi berkas.

| | |
|---|---|
| **Atur** | Merge · Split · Compress · OCR |
| **Konversi** | PDF ↔ JPG · PDF ↔ Word · PDF ↔ PowerPoint · PDF ↔ Excel |
| **AI** | Chat dengan PDF, dengan sitasi per halaman yang bisa diklik |

Dibangun mengikuti [PRD-NusaPDF.md](./PRD-NusaPDF.md) — termasuk keputusan arsitektur beserta harganya, bukan hanya hasil akhirnya.

---

## Menjalankan

```bash
npm install
npm run dev          # http://localhost:3000
```

Ketiga belas alat client-side berfungsi penuh **tanpa konfigurasi apa pun**. Hanya AI PDF yang memerlukan kredensial:

```bash
cp .env.example .env.local   # lalu isi nilainya
```

Tanpa `.env.local`, aplikasi tetap berjalan dan AI PDF menampilkan pemberitahuan "belum diaktifkan" — bukan error.

| Perintah | Fungsi |
|---|---|
| `npm run dev` | Server pengembangan (Turbopack) |
| `npm run build` | Build produksi + typecheck |
| `npm run typecheck` | Typecheck saja |
| `npm run verify` | Jalankan seluruh pemeriksaan di bawah |
| `npm run verify:pdf` | Uji mesin PDF terhadap fixture buatan |
| `npm run verify:ai` | Uji ekstraksi teks, pemotongan, dan failover kunci Gemini |
| `npm run verify:office` | Uji baca/tulis .xlsx & .pptx, mesin tata letak PDF, rekonstruksi PDF → Word, penataan Word → PDF, dan penggambaran PowerPoint → PDF |
| `npm run verify:edit` | Uji Edit PDF: urungkan, tata letak teks, dan letak setiap tambahan di halaman yang diputar atau dipotong |
| `npm run verify:erase` | Uji Hapus isi: yang ada di area benar-benar hilang dari berkas (teks, garis, piksel, komentar, formulir, versi lama), dan sisanya tetap di tempatnya |
| `npm run verify:retype` | Uji ubah teks asli: barisnya dikenali, kata barunya terpasang dengan huruf dan perataan yang benar, kata lamanya hilang dari berkas, dan huruf lain tidak bergeser |
| `npm run convert:word -- <berkas.pdf>` | Jalankan PDF → Word dari terminal, dengan kode yang sama dengan peramban |
| `npm run convert:pdf -- <berkas.docx>` | Jalankan Word → PDF dari terminal, dengan kode yang sama dengan peramban |
| `npm run convert:slides -- <berkas.pptx>` | Jalankan PowerPoint → PDF dari terminal, dengan kode yang sama dengan peramban |
| `npm run convert:ocr -- <berkas.pdf>` | OCR dari terminal: PDF yang bisa dicari, plus .txt dengan kata meragukan ditandai `[?]` |
| `npm run verify:ocr` | Uji OCR dari pindaian buatan sampai PDF yang bisa dicari, dokumen Word, dan lembar Excel: isi, letak teks, tabel, huruf, dan rotasi |

---

## Arsitektur

Pemrosesan bersifat **hybrid**, dan pembagiannya adalah keputusan produk, bukan sekadar teknis:

| Alat | Tempat | Konsekuensi |
|---|---|---|
| Merge, Split, Compress, Edit, PDF↔JPG | **Peramban** | Berkas tidak pernah menyentuh jaringan. Tanpa batas kuota, karena tidak memakai server kami. |
| PDF↔Word, PDF↔PowerPoint, PDF↔Excel | **Peramban** | Sama — lihat batas fidelitasnya di bawah. |
| AI PDF | **Server** | Perlu unggah. Dinyatakan eksplisit ke pengguna sebelum berkas dikirim; dihapus otomatis ≤24 jam. |

13 dari 14 alat berjalan penuh di peramban.

### Mesin PDF

- **`lib/pdf/worker.ts`** — operasi pdf-lib (merge, split, compress, images→PDF) di dalam Web Worker via Comlink. Ini yang akan membekukan UI bila dijalankan di main thread.
- **`lib/pdf/render.ts`** — pdf.js untuk render thumbnail, viewer, dan PDF→gambar. pdf.js sudah memindahkan *parsing* ke worker-nya sendiri; rasterisasi dijalankan satu halaman sekaligus dengan `await` di antaranya agar event loop tetap responsif.
- pdf.js diimpor **dinamis** — ia menyentuh `DOMMatrix` saat evaluasi modul, yang akan menggagalkan prerender Next.

**Kompresi** mendekode ulang gambar JPEG tertanam pada resolusi & kualitas lebih rendah, lalu menulisnya kembali ke struktur PDF yang sama. Halaman **tidak** diraster, sehingga teks tetap dapat diseleksi dan dicari — konsekuensinya dokumen yang isinya hampir seluruhnya teks hanya menyusut sedikit, dan UI menyatakan itu apa adanya.

### Edit PDF

Menambahkan teks, gambar, bentuk, stabilo, dan coretan ke halaman, mengubah baris teks yang sudah ada, dan menghapus isi suatu area sampai hilang dari berkas. Selain dengan dua yang terakhir, isi asli PDF-nya tidak diubah.

- **`lib/edit/marks.ts`** menyimpan setiap tambahan sebagai data, dalam poin dari kiri atas halaman *yang terlihat*, beserta riwayat urungkan/ulangi. Satu geseran atau satu kali mengetik adalah satu langkah.
- **`lib/edit/ink.ts`** mengubahnya menjadi teks di garis dasarnya, garis, dan gambar. Layar (SVG) dan PDF sama-sama digambar dari sini, jadi hasil simpannya sama dengan yang terlihat. Teks memakai berkas huruf yang sama di keduanya, tanpa kerning dan ligatur, dan dipenggal oleh kode kita, bukan oleh peramban.
- **`lib/edit/write.ts`** menulisnya di worker. Rotasi, bagian yang dipotong (CropBox), dan `UserUnit` diperhitungkan, begitu pula halaman yang meninggalkan skala terbuka, seperti buatan sebagian pemindai.
- **`components/edit/`** adalah layarnya. Semuanya bisa dilakukan dengan keyboard: `Enter` di halaman menambah, panah menggeser, `Delete` menghapus.

**Hapus isi** (`lib/edit/erase/`) membuang, bukan menutupi:

- **`content.ts`** membaca petunjuk gambar halaman dan menulisnya ulang tanpa yang ada di area: huruf satu per satu, garis dan bidang dipotong di tepi area, piksel gambar diganti. Yang tidak tersentuh disalin apa adanya, jadi teks lain tetap teks dan tidak bergeser. Isi bersarang (form XObject) disalin dulu bila dipakai di tempat lain.
- **`document.ts`** membuang yang mengulang isinya di luar halaman: komentar, tautan, dan kolom formulir yang kena area (seluruhnya), teks pengganti untuk pembaca layar, judul penanda yang memuat kata yang dihapus, judul dan metadata dokumen, serta setiap objek yang tidak lagi dipakai, termasuk versi lama berkasnya.
- **`leftovers.ts`** adalah pendapat kedua: pdf.js membaca hasilnya dengan caranya sendiri dan mencari huruf yang masih ada di area, atau huruf lain yang hilang atau bergeser.
- Yang tidak bisa dibuang dengan pasti menjadikan halamannya gambar 300 dpi: pindaian CCITT, JBIG2, dan JPEG 2000, JPEG CMYK, isian berpola, gradasi jala, topeng transparansi, dan huruf yang lebarnya tidak diketahui. Bila sesudah itu pun pemeriksaannya gagal, tidak ada berkas yang disimpan.

**Ubah teks asli** (`lib/edit/retype/`) memakai alat yang sama dengan menambah teks: klik tulisan yang ada untuk mengubahnya, klik tempat kosong untuk menulis yang baru. Titik-titik dan garis isian dianggap tempat kosong.

- **`lines.ts`** mengumpulkan huruf yang dibaca pdf.js (`lib/edit/letters.ts`) menjadi baris. PDF tidak menyimpan baris, hanya potongan huruf pada koordinat. Tepi yang dipertahankan (kiri, tengah, kanan, atau keduanya) ditebak dari baris di sekitarnya, dan bisa diganti di panel.
- **`compose.ts`** membandingkan kata demi kata. Yang tidak berubah tetap memakai huruf dan jaraknya; yang baru mengikuti gaya kata yang digantikannya.
- **`fonts.ts`** mencatat huruf apa saja yang dimiliki setiap font dokumen. PDF biasanya hanya membawa huruf yang dipakainya, jadi huruf yang belum terlihat dicari dulu di 60 halaman terdekat. Bila tidak ada, bagian baris dengan font itu memakai huruf pengganti yang mirip, dan panelnya menyebutkannya.
- **`document.ts`** membuang huruf lama satu per satu dengan mesin Hapus isi, lalu menulis yang baru dengan font dan warna asli dokumen, termasuk CMYK. Sebelum sebuah baris ditawarkan, worker memastikan dulu semua hurufnya bisa ditemukan.
- **`check.ts`** membaca hasilnya dengan pdf.js: kata barunya harus ada di tempatnya, dan huruf lain tidak boleh bergeser. Bila tidak, tidak ada berkas yang disimpan.
- Di layar, baris yang diubah tidak ikut digambar di gambar halaman, lalu digambar sendiri dengan font dokumen yang sudah dimuat pdf.js.

Hurufnya pengganti yang lebarnya sama: Liberation Sans/Serif/Mono (Arial, Times New Roman, Courier New) dan Carlito (Calibri, menambah sekitar 600 KB karena disematkan utuh). Teks tambahan bisa dicari dan disalin.

Batasnya:

- Teks asli diubah per baris. Kalimat yang memanjang tidak mengalir ke baris berikutnya; panelnya memperingatkan bila barisnya keluar dari halaman, tetapi tidak bila menimpa isi di sebelahnya.
- Garis bawah, coretan, dan warna latar adalah garis dan bidang tersendiri di PDF, jadi panjangnya tidak mengikuti teks yang diubah. Begitu pula bidang tautan.
- Yang tidak ditawarkan untuk diubah: tulisan di dalam foto atau pindaian (termasuk teks OCR di atasnya), teks tegak Asia Timur, aksara kanan ke kiri, huruf berpola, teks di balik topeng transparansi atau di lapisan yang bisa dimatikan, dan font yang lebarnya tidak diketahui.
- Baris yang diubah ditulis sesudah isi halaman lainnya. Tampilannya sama, tetapi saat semua teks disalin, baris itu bisa muncul di akhir, dan pembaca layar tidak lagi mengenalinya sebagai bagian paragrafnya.
- Mengubah teks bukan pengganti Hapus isi: kata lamanya hilang dari halaman, tetapi judul dokumen, penanda, dan metadata tidak ikut disisir.
- Sesudah disimpan, tambahan menjadi bagian halaman dan tidak bisa dipilih lagi satu per satu.
- Kotak berisi warna hanya menutupi; tulisan di bawahnya masih ada di berkas. Panelnya memperingatkan itu dan menunjuk ke Hapus isi.
- Hapus isi hanya bekerja di area yang ditarik. Nama yang sama di halaman lain tidak ikut, dan berkas lampiran di dalam PDF tidak disentuh (panelnya memperingatkan bila ada).
- Huruf hilang seutuhnya bila bagian tengahnya kena area, walau tepinya masih terlihat di luar penutup. Lebar celahnya tetap, jadi panjang kata yang dihapus masih bisa dikira-kira.
- Foto JPEG yang kena area dikemas ulang (mutu 92), jadi seluruh fotonya berubah sangat sedikit.
- Tanda tangan elektronik di PDF-nya tidak sah lagi sesudah diedit. Panelnya memperingatkan bila ada.
- Kolom formulir yang bisa diisi digambar di atas isi halaman, jadi kolom berlatar warna menutupi teks yang ditaruh di atasnya.
- Emoji dan aksara di luar Latin, Yunani, dan Kiril tidak dimiliki hurufnya; panelnya menyebutkan tanda yang tidak akan ikut.

### Konversi Office

Berjalan di peramban, bukan server. Untuk Excel → PDF dan PDF → Excel, ini keputusan yang punya harga, dan harganya **fidelitas isi, bukan fidelitas tata letak**: teks, daftar, dan tabel berpindah; jenis huruf, posisi gambar, header/footer, dan penomoran halaman asli tidak direkonstruksi. Alternatifnya — LibreOffice dalam kontainer atau API konversi berbayar — memberi kemiripan piksel tetapi membatalkan janji utama produk dan menuntut infrastruktur yang belum ada. Batas tiap alat dicatat di bagian-bagian berikut. Panel PDF → Word, PowerPoint, dan Excel sengaja hanya memuat pilihannya; sesudah konversi, kata hasil pindai yang meragukan tetap diperingatkan (PRD risiko R1).

Pengecualian pertama: **PDF → PowerPoint**. Setiap halaman menjadi satu slide, dalam salah satu dari dua bentuk. Mode gambar merender halamannya, jadi tampilannya terjaga sempurna tetapi teksnya tidak bisa diedit. Mode teks sebaliknya: judul dan poin menjadi kotak teks, sedangkan tata letak asli dan gambar di dalam PDF tidak ikut. Tidak ada pilihan yang memberi keduanya sekaligus; itu memerlukan mesin tata letak yang tidak dimiliki peramban.

### PDF → Word

PDF → Word adalah pengecualian kedua, dan satu-satunya yang menjaga **tata letak sekaligus kemampuan edit**. PDF tidak menyimpan paragraf, tabel, atau daftar — hanya glif, garis, dan gambar pada koordinat. `lib/office/pdf-to-docx/` merekonstruksi strukturnya dari operator gambar PDF itu sendiri:

1. **`lib/pdf/page-content.ts`** membaca daftar operator pdf.js dengan mesin status yang sama dengan renderer (save/restore, transform, clip): teks beserta font aslinya (`Arial-BoldMT` → Arial tebal), warna, garis dan bidang vektor, serta posisi gambar.
2. **`layout.ts`** mengenali footer/header yang berulang di tiap halaman, membangun ulang tabel dari garis tepinya (sel gabungan, batas per sisi, arsiran), mengelompokkan gambar dan diagram, memisahkan konten berdampingan (XY-cut), lalu membentuk paragraf: perataan, indentasi, daftar dengan indentasi gantung, daftar isi bertitik, dan spasi baris terukur.
3. **`write-docx.ts`** menulis .docx yang menempatkan tiap elemen di posisinya. Word tidak punya posisi absolut untuk teks mengalir, jadi posisi dicapai lewat spasi baris "exactly" dan jarak antarparagraf. Konstanta di sana **diukur terhadap Word**, bukan diambil dari spesifikasi — misalnya baseline berada di 0,8 × tinggi baris, dan space-before dibuang setelah page break.

Lima keputusan yang tidak kelihatan dari hasilnya:

- **Lebar kolom teks harus tepat sampai sepersekian poin.** Terukur: pada lebar 451,2pt Word memotong baris persis seperti PDF, pada 451,64pt satu kata tambahan naik dan seluruh paragraf mengalir ulang. Karena itu margin diambil dari tepi baris rata kanan-kiri yang paling umum, lalu dibulatkan ke satuan yang dipakai Word (0,1 cm / 0,05 in).
- **Potongan halaman mengikuti PDF, bukan Word.** Paragraf atau tabel yang terpotong di akhir halaman tetap dua bagian. Menyambungnya menyerahkan paginasi ke Word, yang widow control dan kapasitas halamannya tidak sama dengan aplikasi pembuat PDF — potongannya bergeser satu baris dan semua halaman sesudahnya ikut bergeser.
- **Footer yang patah memendekkan semua halaman.** Nomor halaman rata kanan atau tengah dikenali dari tepi yang diam sewaktu nomornya melebar, lalu ditulis dengan perataan itu. Sampul dan daftar isi tanpa footer menjadi *section* tersendiri, sehingga penomoran sesudahnya mulai dari angka yang sama dengan di PDF.
- **Tabel dengan *cell spacing*** tampil di PDF sebagai kotak-kotak lepas. Kotak yang jaraknya seragam dan menutup seluruh bidangnya disatukan menjadi tabel biasa bergaris tunggal; kotak lain, seperti isian formulir, dibiarkan.
- **Tautan ikut terbawa** (`lib/office/pdf-to-docx/links.ts`). PDF menyimpannya terpisah dari teks, sebagai bidang di halaman, jadi dicari dulu huruf mana yang ditutupinya. Tautan web menjadi *hyperlink*; tautan di dalam dokumen, seperti entri daftar isi, menuju *bookmark* di paragraf pertama di bawah tujuannya. Warna dan garis bawahnya mengikuti PDF. Tautan ke halaman yang tidak ikut diubah, dan yang menjalankan skrip atau membuka berkas, ditinggalkan; teksnya tetap.
- **Gambar dipotong dari render halaman, bukan diekstrak dari stream-nya.** Hasilnya persis seperti yang dilihat pembaca: mask, ruang warna, clipping, gambar yang saling menumpuk, dan diagram vektor beserta labelnya semuanya benar.

Yang ikut: jenis dan ukuran huruf, spasi, perataan, daftar bernomor, tabel lengkap dengan sel gabungan dan arsiran, gambar pada posisinya, tautan, serta footer dan nomor halaman. Batasnya: halaman yang didominasi gambar dengan teks di atasnya (sampul) dibawa sebagai satu gambar penuh, demikian pula diagram dan teks yang menempel di atas gambar.

Halaman hasil pindai dibaca dulu dengan OCR (lihat bagian berikutnya), lalu melewati penata letak yang sama; pilihan "Halaman hasil pindai" di panel hanya berlaku untuk halaman seperti itu. Jenis dan ukuran hurufnya ditebak dari bentuknya, dan bacaannya bisa keliru, jadi angka dan nama perlu dicocokkan. Yang ditambahkan untuk itu:

1. **`lib/ocr/scan-page.ts`** mengukur tiap kata (letak, garis dasar, tebal goresan), garis tabel, dan garis lepas. Tinta yang tersisa, seperti logo, cap, dan tanda tangan, dibawa sebagai gambar di belakang teks.
2. **`lib/ocr/scan-content.ts`** menebak jenis huruf dengan mencocokkan lebar kata terhadap `font-widths.ts`, lalu ukuran dan tebalnya. Hasil ukur selalu sedikit meleset, sedangkan penata letaknya menuntut angka tepat, jadi tepi yang hampir sama disamakan dan kolom teks tiap halaman diluruskan ke posisi yang sama.

Kata meragukan diberi stabilo kuning. Nama yang tertimpa cap atau tanda tangan dan tidak terbaca utuh tetap menjadi gambar. Huruf miring dan warna teks belum dikenali.

Untuk memeriksa dokumen nyata tanpa membuka UI — jalur kodenya sama persis dengan yang dipakai peramban:

```bash
npm run convert:word -- laporan.pdf            # -> laporan.docx
npm run convert:word -- laporan.pdf --pages 3-6
```

### OCR PDF

`lib/ocr/` membaca halaman pindai di peramban dengan Tesseract.js, lalu menaruh hasilnya sebagai teks tak terlihat di atas pindaian aslinya. Tampilan halaman tidak berubah sama sekali.

1. **`read-page.ts`** merender halaman pada 300 dpi, meluruskannya, dan mengembalikan setiap kata beserta letaknya. Halaman yang sudah berisi teks dilewati; pindaian yang hanya diberi footer tanda tangan elektronik tetap dibaca, tanpa menggandakan footernya.
2. **`grid.ts`** menemukan tabel bergaris, termasuk sel gabungan. Tiap sel dibaca sendiri, karena membaca tabel sekaligus membuat garis dan baris tercampur.
3. **`engine.ts`** dan **`merge.ts`** menjalankan dua model sekaligus. Model `ind` memimpin, tetapi tidak pernah dilatih mengenal `%`: "87,5%" dibacanya "87,526". Model `eng` mengisi karakter yang tidak dikenal itu, dan kata yang dibaca berbeda oleh keduanya dihitung sebagai meragukan.

Mesin dan modelnya disalin ke `public/tesseract/` saat build, sehingga tidak ada permintaan ke CDN pihak ketiga. Pemakaian pertama mengunduhnya sekitar 6 MB, juga dari PDF → Word dan PDF → Excel.

Akurasinya terbatas. Pada satu halaman tabel nyata (224 sel, huruf kecil), 81% sel terbaca tepat; 42 dari 43 sel yang salah termasuk yang ditandai meragukan. Angka romawi seperti "III/a" paling sering salah. Tulisan tangan belum didukung.

### PDF → Excel

Setiap halaman menjadi satu lembar. Hasilnya paling akurat untuk tabel bergaris, atau yang kolomnya rapi sejajar; halaman berisi paragraf biasa jatuh menjadi satu kolom. Pada hasil pindai, logo, cap, dan tulisan yang tertimpa cap tidak ikut, dan bacaannya bisa keliru: angkanya perlu dicocokkan sebelum dipakai.

**`lib/office/sheet-layout.ts`** menyusun lembar kerja dari baris cetak dan tabel bergaris. Tabel dituang sel demi sel beserta sel gabungannya; teks berkolom tanpa garis dipisah di celah putih yang menurun sepanjang barisnya; sisanya satu baris cetak per baris lembar kerja. Bila badan tabel hanya bergaris tegak, barisnya dikenali dari kolom angka, karena angka tidak pernah terbungkus ke baris berikutnya.

Masukannya datang dari dua arah. Pada PDF digital, `readRuledTables` di `pdf-to-docx/layout.ts` memakai pengenal garis yang sama dengan PDF → Word; halaman tanpa tabel bergaris tetap memakai tebakan kolom di `extractTable`. Pada hasil pindai, **`lib/ocr/scan-sheet.ts`** memakai hasil ukur OCR, dan sel yang bacaannya meragukan, atau yang bertinta tetapi tidak terbaca, diberi warna kuning.

**`lib/office/numbers.ts`** memutuskan mana yang angka, juga untuk PDF digital. "1.250" berarti seribu dua ratus lima puluh, kecuali angka lain di lembar itu jelas memakai titik desimal. NIP, nomor rekening, dan kode berawalan nol tetap teks, karena Excel hanya menyimpan 15 digit dan membuang nol di depan.

### Word → PDF

Pengecualian ketiga, arah sebaliknya. `lib/office/docx-to-pdf/` adalah penata huruf kecil yang meniru Word, bukan pengubah ke HTML:

1. **`document.ts`** membaca .docx menjadi model: seksi (ukuran halaman, margin, header/footer biasa, halaman pertama, dan halaman genap), paragraf dengan properti yang sudah diwariskan dari gaya, run, tab, field PAGE/NUMPAGES, tabel (termasuk tabel mengambang), gambar inline, serta objek jangkar — gambar, bentuk, kotak teks, dan grup.
2. **`styles.ts`** menyelesaikan rantai gaya (docDefaults → gaya tabel → gaya paragraf → gaya karakter → langsung), tema (huruf dan warna), serta penomoran.
3. **`layout.ts`** memecah baris dan halaman, lalu **`render.ts`** menggambarnya dengan pdf-lib.

Kemiripan tampilan bergantung pada huruf. Karena itu `public/fonts/` membawa pengganti yang **metriknya identik** dengan huruf Windows, jadi setiap kata selebar aslinya dan pemenggalan baris ikut sama: Liberation Sans/Serif/Mono (Arial, Times New Roman, Courier New), Liberation Sans Narrow (Arial Narrow), Carlito (Calibri), dan Caladea (Cambria, juga huruf di dalam persamaan). Aptos, huruf bawaan Word sejak 2023, tidak boleh disertakan; yang disimpan hanya lebar huruf dan kerningnya, dan teksnya digambar dengan Carlito yang ditarik selebar aslinya. Caladea yang dipakai harus rilis 2013 (versi 1.002, dari ChromeOS): versi di Google Fonts sejak 2020 digambar ulang dan tidak lagi selebar Cambria. Huruf Yunani, Kiril, dan beberapa tanda yang tidak dimilikinya digambar dengan Liberation Serif selebar Cambria. Lisensinya (OFL, Apache 2.0, dan GPLv2 dengan pengecualian font) ada di sebelah berkasnya. Huruf hanya diunduh bila dokumen memakainya. Carlito disematkan utuh karena subsetting pdf-lib merusak glifnya.

Aturan tata letaknya **diukur terhadap Word**, dengan membandingkan posisi baris dari Word sendiri dan hasil ekspor PDF-nya, bukan diambil dari spesifikasi:

- Tinggi baris "single" mengikuti metrik win (ascent + descent), ditambah lineGap bila huruf memintanya. Spasi "multiple" hanya menambah (faktor − 1) × tinggi dasar. Tanda paragraf hanya menentukan tinggi baris yang tidak berisi teks terlihat, dan karakter tab tidak pernah menentukannya.
- Rata kanan-kiri boleh **menyempitkan** spasi hingga 75% supaya satu kata lagi muat, termasuk spasi tepat sebelum kata itu.
- Jarak antarparagraf memakai max(after, before). Space-before dibuang di awal halaman. Widow/orphan control aktif secara bawaan.
- Tinggi baris tabel sudah termasuk tebal garis tepinya. Tinggi minimum baris tidak menghitung margin atas-bawah sel. Tabel dengan *cell spacing* menggambar tiap sel sebagai kotak sendiri, berjarak dua kali lipat dari tepi tabel; sel terluarnya diberi tempat selebar garis luar tabel, tetapi yang digambar garis dalamnya. Di dokumen mode lama (sebelum Word 2013) teks sel pertama yang sejajar dengan margin, bukan garis tabelnya. *Contextual spacing* membandingkan paragraf dengan tetangganya di sel sebelah juga, dan setiap akhir baris tabel dihitung sebagai paragraf bergaya bawaan.
- Baris tabel boleh **terpecah** ke halaman berikutnya (kecuali ditandai tidak boleh). Pemotongan hanya di antara baris teks, dengan widow/orphan control berlaku juga di dalam sel. Gambar tetap bersama paragraf jangkarnya. Bila ada sel yang tidak kebagian satu baris pun, seluruh baris pindah.
- Teks **mengalir mengelilingi** gambar mengambang (square, tight, top-and-bottom), mengikuti poligon wrap baris per baris, di kiri lalu kanan pada baris yang sama. Satu baris baru diletakkan di samping gambar bila kata pertamanya muat. Paragraf kosong butuh celah minimal sekitar 10 pt. Gambar yang tidak muat di sisa halaman bisa membawa paragrafnya ke halaman berikut (aturannya di bawah), juga di dalam sel tabel. Objek bergantung dari puncak paragrafnya, di atas jarak sebelum paragraf, dan sudah berada di tempatnya sebelum baris pertama disusun.

- **Kepala, kaki, dan nomor halaman** yang tidak disebut sebuah bagian (section) diwarisi dari bagian sebelumnya, tiap jenis (biasa, halaman pertama, halaman genap) sendiri-sendiri; bentuk angkanya (i, ii, iii) tidak ikut diwarisi. Paragraf kosong penutup bagian tidak pernah membuka halaman sendiri. Bagian yang harus mulai di halaman ganjil atau genap didahului lembar kosong bila perlu. Kepala halaman yang lebih tinggi dari marginnya mendorong isi ke bawah.
- **Jorokan daftar dan subjudul bernomor** berlaku di tempat nomornya dipasang, di gaya atau langsung di paragraf: ia menggantikan jorokan yang ditetapkan sebelumnya, dan kalah oleh jorokan yang ditulis di tempat yang sama atau sesudahnya. Mengeluarkan paragraf dari daftar mengembalikannya ke tepi kiri. Paragraf kosong yang tandanya disembunyikan hilang tanpa bekas, tetapi tetap menambah hitungan daftarnya.
- **Teks dari halaman web**, termasuk daftar pustaka buatan Mendeley, berada di dalam kotak yang dicatat di `word/webSettings.xml`. Margin kiri dan kanan kotak yang bersarang dijumlahkan dan ditambahkan pada jorokan paragrafnya. Margin atas dan bawahnya hanya berlaku di tepi kotak, dan yang terbesar menang atas jarak paragraf. Garis tepi kotak belum digambar.
- **Bentuk dan diagram alir** digambar oleh `lib/office/geometry.ts`, yang juga dipakai PowerPoint → PDF karena keduanya memakai definisi bentuk yang sama: garis siku dan lengkung dengan titik beloknya, simbol diagram alir, bentuk bebas, dan bidang teks tiap bentuk. Panah berukuran 2, 3, atau 5 kali tebal garis (dihitung minimal 2 pt) dan searah ujung garisnya. Teks di Word masih menjauh setengah tebal garis tepi, jarak setelah paragraf terakhir ikut dihitung saat teks ditengahkan, dan teks yang lebih tinggi dari kotaknya dimulai dari atas lalu dipotong di batas dalamnya. Teks, gambar, dan anggota grup ikut diputar dan dibalik bersama bentuknya (`placeText`, `withinGroup`), begitu pula teks yang menurun, menaik, atau diminta tetap tegak. Bentuk yang rebah (diputar 45–135°) memakai tempat kotaknya yang sudah berputar. Word dan PowerPoint berbeda di poros putar teksnya sendiri, tepi teks yang tetap tegak, dan letak teks di bentuk yang dibalik.
- **Tabel mengambang** diletakkan dari teks, margin, atau tepi halaman, dengan jarak atau perataan yang diminta. Sejak Word 2013 tepi luar garisnya yang dihitung, sebelumnya teks sel pertamanya. Teks mengalir di atas, di samping, lalu di bawahnya; bila tabelnya naik ke teks yang sudah ditata, halaman itu ditata ulang mengelilinginya (`foreseen`). Yang melewati kaki halaman terbelah dan teks sesudahnya lanjut di samping sisanya, kecuali yang diletakkan dari margin atau halaman di dokumen lama: itu boleh masuk ke margin bawah. Yang menentukan adalah berapa barisnya yang muat di bawah teks jangkarnya, seolah tabel biasa. Bila tidak semua muat dan letaknya di atas jangkar, tabel dan paragrafnya pindah bersama ke halaman berikutnya; sebelum Word 2013 hanya baris yang tidak muat yang pindah. Letaknya tidak pernah keluar dari tepi atas kertas. Baris judul yang lebih tinggi dari satu halaman terbelah sejak Word 2013, juga di tabel biasa. Dua tabel yang letaknya sama persis bersambung, yang tidak boleh bertumpuk bergeser ke samping, dan tabel biasa mengisi tempat di sampingnya bila muat. Di dalam sel letaknya dihitung dari selnya; di kepala dan kaki halaman ia tidak mendorong isi, melainkan isi yang mengalir di sampingnya.
- **Baris tersisa di samping objek mengambang** dijaga seperti di halaman biasa: paragrafnya ditata dulu, lalu ditata ulang bila satu barisnya tertinggal atau terbawa sendirian (`flowAround`). Baris yang pindah halaman dihitung selebar halaman barunya. "Keep lines together" dan "Keep with next" ikut berlaku. Sebelum Word 2013 baris di samping objek tidak dijaga, dan jarak sesudah paragraf harus ikut muat di halaman. Gambar yang melewati margin bawah ditarik naik ke margin itu; bila dengan begitu ia mengenai baris pertama, paragrafnya pindah ke halaman berikutnya. Sebelum Word 2013 hanya tepi kertas yang menahannya.
- **Rata kiri-kanan dan tab.** Spasi hanya dirapatkan untuk memuat satu kata lagi bila tanpa kata itu barisnya harus direnggangkan sedikitnya dua kali lipat. Tab kanan di tepi atau di luar indentasi kanan boleh memakai indentasi itu, dan titik-titiknya berdiri pada kisi yang sama di seluruh halaman.
- **Tanda yang tidak dimiliki hurufnya** (`signs.ts`): ⇒, ℃, ✓, ☐, ★, dan sekitar 240 lainnya dipinjam Word dan PowerPoint dari Cambria Math atau Segoe UI Symbol. Lebar dan tinggi baris mengikuti huruf pinjaman itu (di PowerPoint tinggi barisnya tetap); bentuknya digambar dengan huruf Symbol dan ZapfDingbats bawaan pembaca PDF, jadi tidak ada berkas huruf tambahan. ℃ digambar dan tersalin sebagai °C.
- **Huruf Symbol, Wingdings, Wingdings 2 dan 3, serta Webdings** (`symbol-fonts.ts`): tandanya dikenali dari nomornya, baik disisipkan sebagai simbol maupun diketik sebagai huruf biasa ("a" dalam Symbol adalah α), termasuk butir PowerPoint. Lebar dan tinggi barisnya sama dengan aslinya; bentuknya dari Symbol dan ZapfDingbats bawaan pembaca PDF atau digambar sebagai bentuk sederhana. Gambar yang tak ada padanannya (kotak surat, zodiak, sebagian besar Webdings) tampil sebagai bulatan.
- **Tanda hubung.** Baris boleh putus setelah `-`, U+2010, U+2012, en dash, dan em dash, tetapi tidak setelah tanda hubung tak putus (Ctrl+Shift+-, U+2011) dan U+2015. Tanda hubung opsional (Ctrl+-) hanya tampak bila barisnya putus di sana; karakter U+00AD yang diketik selalu tampak. Huruf yang tidak memiliki U+2010 atau U+2011 menggambar tanda hubung biasa.
- Pemisah baris (Shift+Enter) di akhir paragraf membuka satu baris kosong.
- **Garis dan arsiran paragraf** (`borders.ts`) mengambil tempat sebesar jarak dan tebalnya, juga di kop surat. Paragraf berurutan dengan garis dan tepi yang sama berbagi satu kotak; kotak yang terpotong halaman tetap terbuka di potongannya; di samping gambar mengambang garisnya berhenti sebelum gambarnya. Garis gelombang digambar lurus dan garis timbul satu warna.
- **Pangkat, indeks, dan kapital kecil** berukuran setengah poin terdekat, seperti Word: pangkat dan indeks 0,65 kali ukuran teksnya (Aptos dan Gill Sans 0,6), huruf kecil pada kapital kecil 0,8 kali, sedangkan kapital, angka, dan tanda bacanya tetap. Naik dan turunnya mengikuti permintaan hurufnya sendiri, asal tidak keluar dari barisnya; tinggi baris tetap setinggi teks ukuran penuh. Teks yang dinaikkan atau diturunkan manual (`w:position`) melebarkan barisnya. Diukur pada delapan huruf dan 14 ukuran: letaknya meleset paling jauh setengah poin, kecuali Gill Sans pada 9, 11, dan 36 pt, yang di Word sendiri melompat.
- **Garis bawah dan coretan** (`underline.ts`) berada di tempat dan setebal yang diminta huruf aslinya; angkanya disimpan di `metrics.ts` karena huruf penggantinya meminta tempat lain. Teks campuran yang digarisbawahi mendapat satu garis, dengan tempat dan tebal rata-rata menurut lebar teksnya; pangkat menumpang di garis itu, sedangkan indeks dan teks yang diturunkan bergaris sendiri. Tab ikut bergaris, spasi di ujung baris tidak (kecuali dokumennya meminta, `w:ulTrailSpace`). Semua jenis garis Word didukung: ganda, tebal, per kata, putus-putus, dan gelombang. Diukur pada delapan huruf dan 14 ukuran: meleset paling jauh 0,3 pt.
- **Sorotan dan arsiran teks** menyambung di spasi dan tab, setinggi barisnya tanpa jarak baris tambahan; spasi di ujung baris tidak ikut. Pola arsiran (`pct25`, `solid`, …) dicampur menjadi satu warna seperti di Word; garis-garisnya digambar sebagai warna rata. Teks berwarna otomatis menjadi putih bila arsiran di belakangnya (teks, paragraf, sel, atau kotak teks) lebih gelap daripada 60 dari 255; sorotan tidak dihitung.
- **Tinggi baris** tidak pernah ditentukan oleh spasi, berapa pun ukurannya. Jarak baris di bawah satu merapatkan bagian atas dan bawah teksnya.
- **Gaya tabel** (`table-style.ts`) ikut mewarnai bagian-bagian tabelnya: baris judul, baris terakhir, kolom tepi, belang baris dan kolom, serta sel sudut, lengkap dengan arsiran, garis, huruf, jarak, dan perataannya. Urutan menangnya diukur di Word dan berbeda dari spesifikasinya: belang kolom mengalahkan belang baris, dan baris tepi mengalahkan kolom tepi. Semua baris judul yang diulang dihitung baris pertama, kolom dihitung per sel, dan gaya tanpa ukuran belang tidak berbelang. Baris atau kolom tepi hanya dikecualikan dari belang bila gayanya mengaturnya, dan tabel di dalam tabel tidak mewarisi gaya tabel luarnya.
- **Garis tabel** (`borders.ts`): di garis yang dipakai dua sel, yang tampil adalah yang hasil kali tebal dan nomor jenisnya lebih besar, lalu yang lebih gelap, dari mana pun asalnya; garis putus-putus selalu kalah dari garis utuh. Tabel yang terpotong halaman ditutup dengan garis bawahnya dan dibuka lagi dengan garis atasnya, yang ikut memakan tempat. Tabel diratakan menurut tepi luar garisnya (dokumen Word 2013 ke atas). Garis ganda, putus-putus, dan sejenisnya digambar seperti garis paragraf; garis timbul berwarna dua hanya di tabel yang selnya berjarak.
- **Lebar kolom** (`table-grid.ts`) dihitung ulang seperti Word: dari lebar yang diminta sel dan tabel, dan dari isinya, bukan dari kisi yang tertulis di berkas, yang di berkas buatan program lain sering tidak cocok. Kolom berpersen didahulukan, lalu yang berlebar tetap, dan yang tidak meminta apa-apa menampung sisanya. Sel yang isinya terlalu lebar (tabel di dalam sel, gambar, kata panjang) melebarkan kolomnya, dan kolom lain menyusut sampai batas kata terpanjangnya. Tabel berhenti di tepi kanan halaman, kecuali lebarnya ditentukan sendiri; tabel berlebar tetap tidak menyesuaikan isi. Bila hasilnya nyaris sama dengan kisi berkas, kisi itulah yang dipakai.
- **Mulai di halaman baru di dalam tabel**: baris pindah ke halaman berikutnya bila paragraf pertama di sel pertamanya memintanya; judul yang diulang ikut, dan sel yang digabung tegak terbelah di sana. Permintaan di tempat lain dalam tabel, dan pemisah halaman di dalam sel, diabaikan seperti di Word.
- **Tetap bersama yang berikutnya** ("Keep with next") berlaku untuk seluruh rantai, bukan hanya satu paragraf ke bawah: subjudul berurutan, baris tabel (ditentukan paragraf pertama di sel pertamanya), dan teks di bawah tabelnya pindah bersama. Rantai yang lebih tinggi dari satu halaman mulai di halaman baru lalu terbelah seperti biasa. Beda aturan Word 2010 dan 2013 ke atas diikuti.
- **Sel yang digabung tegak** terbelah di kaki halaman: baris diisi menurut tinggi selnya sendiri, isi sel gabungan yang tidak muat berlanjut di halaman berikutnya, dan hanya baris terakhirnya yang meninggi untuk menampung sisanya. Baris yang diminta setinggi tertentu mendapat tinggi itu di kedua halaman. Bila tinggi barisnya dipaku ("Exactly") dan isi gabungannya tidak muat, Word menyembunyikan kelebihannya; di sini barisnya ditinggikan agar tidak ada teks yang hilang.
- **Paragraf yang barisnya dijaga utuh** ("Keep lines together") tidak terbelah di dalam sel, seperti di Word 2013 ke atas; Word 2010 mengabaikannya di sana. "Keep with next" pada paragraf mana pun di dalam sel juga dijaga. Paragraf atau baris tabel yang lebih tinggi dari satu halaman tetap terbelah, agar tidak ada teks yang hilang; di atas baris utuh yang tidak muat bersamanya, baris judul tidak diulang.
- **Teks tegak di sel tabel** ("Text Direction") ditulis naik atau turun, dengan baris sepanjang tinggi baris tabelnya, atau sepanjang semua baris yang digabung. Seperti di Word, teks itu tidak meninggikan barisnya dan yang tidak muat terpotong di tepi sel, gambar di antaranya tetap berdiri, dan bila barisnya terbelah halaman teksnya utuh di bagian pertama. Kolom otomatis hanya menyediakan satu baris untuk tiap paragraf tegak. Beda perataan Word 2010 dan 2013 ke atas diikuti.
- **Tautan** (`links.ts`) bisa diklik di PDF-nya: ke web, surel, dan telepon, serta ke tempat lain dalam dokumen (daftar isi dari judul sampai nomor halamannya, rujukan silang, penanda), termasuk di sel tabel, kotak teks, kepala dan kaki halaman, dan pada gambar. Tautan yang terpotong baris mendapat satu bidang per baris; Word memberi satu bidang yang juga menutupi teks di sekitarnya. Tautan ke penanda yang tidak ada dilewati, seperti di Word. Tautan ke berkas di komputer dan `javascript:` sengaja tidak ditulis.
- **Tabel di dalam sel** terbelah di kaki halaman menurut baris dan teksnya sendiri, berapa pun tingkatnya. Seperti di Word, baris judulnya tidak diulang di halaman berikutnya.
- **Tabel dengan *cell spacing*** ditutup dengan garis luarnya di setiap kaki halaman, berjarak satu kali dari selnya, dan garis itu ikut memakan tempat. Di sisi sel yang tanpa garis, garis tegak lurusnya menerus sampai ke batas sel sebelahnya; sisa sel gabungan di halaman berikutnya juga terbuka di atas. Tinggi baris "Exactly" di sini mencakup jarak di atas teks, tidak yang di bawahnya.
- **Persamaan** disusun seperti Word, dari tetapan yang tersimpan di dalam huruf Cambria Math: pecahan, pangkat dan indeks, akar, jumlah dan integral, matriks, kurung yang membesar, aksen. Persamaan yang sendirian di barisnya disetel besar dan di tengah; bila ada teks di sebelahnya, sekalipun hanya spasi, ia disetel kecil di dalam baris. Nomor di belakang `#` menempel di tepi kanan. Jarak antartanda, lekuk tempat indeks merapat, dan kemiringan huruf mengikuti tabel huruf itu (`math-metrics.ts`, hanya angka); satu spasi yang diketik setelah koma tidak dihitung dua kali, dan i atau j di bawah topi kehilangan titiknya. Diukur pada lebih dari 70 bentuk persamaan: jarak antarbaris meleset kurang dari 1 pt dari PDF buatan Word (kecuali kurung berpangkat, 1,6 pt). Cambria Math tidak boleh disertakan, jadi hurufnya digambar dengan Caladea (huruf Yunaninya Liberation Serif) selebar aslinya dan tetap berupa teks yang bisa dicari.

Diuji pada dua laporan nyata. Pada laporan 20 halaman, setiap baris jatuh di halaman yang sama dengan PDF buatan Word, dengan selisih posisi rata-rata sekitar 0,2 pt. Pada laporan 23 halaman yang penuh gambar mengambang di dalam sel tabel, 737 dari 751 baris jatuh di halaman yang sama. Yang belum digambar: grafik bawaan Word (chart) dan SmartArt. Huruf di luar daftar di atas memakai pengganti terdekat, sehingga pemenggalannya bisa bergeser.

```bash
npm run convert:pdf -- laporan.docx            # -> laporan.pdf
```

### PowerPoint → PDF

`lib/office/pptx-to-pdf/` menggambar setiap slide seperti PowerPoint menampilkannya, satu halaman PDF per slide pada ukuran slide aslinya.

1. **`deck.ts`** membaca .pptx dan menyelesaikan seluruh rantai warisannya. Placeholder di slide mewarisi posisi, gaya teks, dan pengaturan badan teks dari placeholder layout, lalu dari master. Di bawahnya ada gaya teks master, gaya tabel, serta warna, huruf, dan gaya isian/garis dari tema. Keluarannya kotak mutlak, warna konkret, dan format teks yang sudah jadi.
2. **`layout.ts`** menggambar bentuk dari geometri preset atau kustomnya, beserta rotasi, flip, dan panah (`lib/office/geometry.ts`, dipakai bersama mesin Word). Gambar diberi crop, tabel tumbuh mengikuti isinya, dan teks ditata di dalam *text rectangle* bentuknya, misalnya menjauhi sudut persegi membulat atau berada di tengah belah ketupat.
3. **`lib/office/emf.ts`** memutar ulang gambar EMF (tabel yang ditempel dari Excel/Word) sebagai garis, isian, dan teks vektor, karena peramban tidak bisa menampilkan EMF.

Aturan teksnya **diukur dari ekspor PDF PowerPoint sendiri** dengan dek kalibrasi yang dibuat lewat PowerPoint:

- Baris 100% setinggi 1,2 × ukuran huruf, untuk huruf apa pun. Baseline berada di proporsi ascent/(ascent+descent) huruf itu. Di atas 100% dan pada spasi tepat, baseline di ¾ tinggi baris.
- Space-before paragraf pertama diabaikan. Spasi persen dihitung dari 1,2 × ukuran huruf.
- Autofit memperkecil huruf ke **poin bulat** (18 pt × 92,5% digambar 17 pt), dan baris dipotong pada ukuran itu.
- **Kerning** berlaku mulai ukuran ambang (`kern="1200"`), juga untuk pasangan dengan spasi. Kata yang melewati batas baris sampai 0,05 pt tetap muat. Terukur: 0,044 pt muat, 0,064 pt pindah baris.
- Spasi tak-putus ikut direnggangkan saat rata kanan-kiri, tetapi melekat pada kata sebelumnya. Baris boleh putus setelah tanda hubung biasa, tetapi tidak setelah U+2010 dan U+2011; U+00AD hanya tampak bila barisnya putus di sana.

Huruf Office yang tidak punya kembaran terbuka, seperti Gill Sans MT, diukur dengan **tabel lebar dan kerning aslinya** (`docx-to-pdf/metrics.ts`: hanya angka, tanpa bentuk glif). Hurufnya digambar dengan Carlito yang direntangkan kata per kata ke lebar itu, sehingga pemenggalan baris tetap sama. Di Word, kerning hanya dipakai bila teksnya memintanya (`w:kern`, dari ukuran yang disebutnya), seperti judul gaya Title dan dokumen Word terbaru.

Diuji pada paparan nyata 29 slide yang penuh placeholder, tabel, konektor, gambar, dan EMF: 359 dari 359 baris teks jatuh di posisi yang sama dengan PDF buatan PowerPoint, dengan selisih rata-rata 0,2 pt. Gambar yang jauh lebih tajam dari ukuran tampilnya diperkecil ke sekitar 220 ppi di peramban, seperti ekspor Office sendiri. Yang belum digambar: animasi, video, chart, SmartArt, dan efek bayangan/pantulan. Gradien digambar sebagai warna rata-ratanya.

```bash
npm run convert:slides -- paparan.pptx         # -> paparan.pdf
```

Pustaka: `docx` (tulis .docx), `@pdf-lib/fontkit` (menyematkan huruf TrueType), `pptxgenjs` (tulis .pptx). Pembaca `.xlsx` dan `.pptx` ditulis sendiri di `lib/office/` di atas `fflate` — build npm SheetJS membawa advisory prototype-pollution **tanpa perbaikan**, dan itu tidak bisa diterima ketika input-nya berkas yang diseret pengguna. Seluruh pustaka berat diimpor dinamis agar hanya terunduh saat alatnya dibuka.

`lib/office/pdf-writer.ts` adalah mesin tata letak kecil di atas pdf-lib: pdf-lib menggambar teks pada koordinat dan tidak mengenal alur, pembungkusan, atau paginasi. Font standar PDF ber-encoding WinAnsi dan pdf-lib **melempar galat** pada karakter di luarnya — karena itu ada `sanitise()`, supaya satu tanda kutip miring tidak menggagalkan seluruh konversi.

Format lama `.doc`, `.ppt`, `.xls` sengaja ditolak: keduanya wadah biner OLE, bukan arsip XML, jadi pembaca di sini memang tidak bisa membukanya.

### AI PDF — RAG

Alurnya: teks diekstrak per halaman di server (pdf.js *legacy build*, satu-satunya yang jalan di Node) → dipotong ~1.200 karakter dengan tumpang tindih 200, **tanpa pernah melintasi batas halaman** → di-embed dengan `gemini-embedding-001` pada 768 dimensi → disimpan di pgvector → saat bertanya, pertanyaan di-embed lalu 10 potongan teratas diambil dan diberikan ke model.

Batas halaman dijaga utuh karena itulah yang membuat sitasi `[hal. N]` akurat: potongan yang membentang di halaman 6 dan 7 hanya bisa diatribusikan ke salah satunya. Nomor halaman menjadi fakta tercatat, bukan ingatan model — dan halaman yang boleh disitasi dibatasi hanya pada yang benar-benar dilihat model, sehingga sitasi tidak bisa mengarah ke halaman keliru.

Sitasi memakai penanda inline `[hal. N]`, bukan structured output — JSON tidak dapat di-stream sebagai prosa yang enak dibaca, sedangkan penanda inline mengalir alami lalu diubah menjadi chip yang dapat diklik saat render.

Embedding memakai *task type* asimetris (`RETRIEVAL_DOCUMENT` untuk potongan, `RETRIEVAL_QUERY` untuk pertanyaan) dan dinormalisasi ulang setelah dipangkas ke 768 dimensi — tanpa itu, norm-nya melenceng dan merusak jarak kosinus.

### Kolam kunci Gemini

Hingga empat kunci (`GEMINI_API_KEY`, `GEMINI_API_KEY_2..4`) membentuk kolam failover di `lib/ai/key-pool.ts`. Ketika satu kunci mencapai batas per-menit atau per-hari, kunci itu diberi masa tenang (90 detik untuk rate limit, 3 jam bila pesannya menandakan batas harian) dan permintaan berpindah ke kunci berikutnya. Titik awal berputar antar permintaan agar beban tersebar.

Yang penting: **hanya galat kuota** yang memicu failover. Permintaan yang salah bentuk diteruskan apa adanya — kalau tidak, satu kesalahan klien akan menghanguskan keempat kunci sekaligus. Perilaku ini diuji di `npm run verify:ai`.

Status kolam bersifat per-instance dan disimpan di memori; pada platform serverless tiap instance belajar sendiri kunci mana yang habis. Biayanya satu permintaan sia-sia per instance per kunci — jauh lebih murah daripada membaca penyimpanan bersama pada setiap panggilan.

### Variabel di Vercel

Enam variabel harus diisi di dashboard Vercel sebelum deploy pertama. Nilainya tidak pernah ikut ter-commit — yang ada di repo hanya `.env.example`.

| Variabel | Sensitive | Catatan |
|---|---|---|
| `NEXT_PUBLIC_SUPABASE_URL` | tidak perlu | Disisipkan ke bundle peramban saat build |
| `NEXT_PUBLIC_SUPABASE_ANON_KEY` | tidak perlu | Sama — yang menjaga data adalah RLS, bukan kerahasiaan kunci ini |
| `SUPABASE_SERVICE_ROLE_KEY` | **ya** | Melewati seluruh RLS |
| `GEMINI_API_KEY` | **ya** | Minimal satu; `_2`–`_4` opsional untuk failover |
| `GEMINI_MODEL_FAST` | tidak perlu | Opsional; kosong = `gemini-3.7-flash` |
| `CRON_SECRET` | **ya** | Tanpa ini `/api/cron/purge` menonaktifkan diri dan retensi tidak ditegakkan |

Variabel `NEXT_PUBLIC_*` dibaca **saat build**, bukan saat runtime — menambahkannya ke deployment yang sudah jadi tidak berpengaruh sampai ada build ulang.

### Deployment

`vercel.json` mengunci dua hal:

- **`regions: ["sin1"]`** — fungsi berjalan di Singapura, sekitar 5–15 ms dari Supabase. Region default Vercel ada di Amerika, dan setiap panggilan database akan menyeberangi Pasifik (~200–250 ms). Route ingest melakukan belasan round trip plus mengunduh berkas hingga 50 MB dari storage, jadi region yang salah langsung memakan anggaran 60 detik.
- **Cron `/api/cron/purge`** pukul 02:00 WIB (`0 19 * * *`, jadwal cron Vercel memakai UTC) — menghapus dokumen AI PDF yang lewat masa simpan.

Endpoint purge dilindungi `CRON_SECRET`; tanpa nilai itu ia menonaktifkan diri (503) alih-alih terbuka, karena endpoint hapus-massal tanpa autentikasi adalah masalah yang jauh lebih besar daripada cron yang tidak jalan.

> **Catatan retensi:** paket Hobby membatasi cron **sekali sehari**, sehingga jarak terburuk antara kedaluwarsa dan penghapusan bisa mencapai ~48 jam. Bila Anda ingin klaim "24 jam" berlaku ketat, sapuan perlu dijalankan setiap jam — lewat paket Pro, atau `pg_cron` + `pg_net` di Supabase yang memanggil endpoint yang sama.

### Auth

Supabase `signInAnonymously()` memberi setiap pengunjung `auth.uid()` sungguhan sejak kunjungan pertama. Akibatnya seluruh kebijakan RLS cukup berupa pemeriksaan kepemilikan sederhana — tidak ada jalur "tamu" terpisah — dan `linkIdentity()` mempertahankan uid yang sama sehingga riwayat percakapan ikut terbawa saat pengguna mendaftar.

Kuota ditegakkan **sepenuhnya di server** (`lib/ai/quota.ts`); meteran di UI hanya menampilkannya. Kuota dicadangkan sebelum panggilan Gemini dan dikembalikan bila gagal, sehingga error tidak pernah memotong jatah pengguna.

---

## Struktur

```
app/
  (tools)/            13 alat client-side
  ai-pdf/             ruang kerja AI
  api/                route handler (dokumen, percakapan SSE, kuota)
  privasi/ bantuan/ faq/ tentang/ + 4 halaman legal
components/
  shell/ home/ tools/ ai/ content/ ui/
lib/
  pdf/                worker + render + ekstraksi teks berposisi + page-content
  ocr/                OCR: dua model Tesseract, pendeteksi tabel, pembaca halaman
  office/             ooxml, xlsx, pptx, pdf-writer, convert
  office/pdf-to-docx/ PDF → Word: tata letak, tabel, gambar, footer
  office/docx-to-pdf/ Word → PDF: gaya, pemecahan baris & halaman, gambar, bentuk
  office/pptx-to-pdf/ PowerPoint → PDF: warisan master/layout, bentuk, tabel, teks
  office/emf.ts       pemutar ulang gambar EMF (vektor dan teks)
  ai/                 gemini, embed, retrieve, kuota, key-pool
  supabase/           client, server, config
  store/queue.ts      antrean berkas — HANYA di memori
  hooks/ errors.ts tools.ts utils.ts
public/fonts/         huruf bermetrik identik untuk Word/PowerPoint → PDF (+ lisensi)
supabase/migrations/  skema + RLS + pgvector
scripts/              copy worker pdf.js, 3 skrip verifikasi
```

### Kontrak privasi dalam kode

- `lib/store/queue.ts` menyimpan objek `File` di memori dan tidak pernah mempersistensinya.
- Tidak ada tabel untuk alat client-side di `supabase/migrations/` — tidak ada yang bisa disimpan karena berkasnya tidak pernah sampai.
- `usage_events` hanya mencatat metadata (nama alat, ukuran, durasi, sukses/gagal), tidak pernah isi berkas.

---

## Design system

Mengikuti PRD §6 (Mastercard-inspired). Token didefinisikan sekali di `app/globals.css` sebagai `@theme` Tailwind v4.

Tiga aturan yang paling mudah dilanggar:

1. **Radius hanya ≤6px, 20–40px, atau ≥99px.** Tidak pernah 8–16px — di situlah tampilan mulai terasa generik.
2. **Teks isi berbobot 450**, bukan 400. Sofia Sans dimuat sebagai font variabel justru agar 450 menjadi bobot sungguhan.
3. **Signal Orange (`#CF4500`) hanya untuk consent/legal.** Memakainya sebagai CTA marketing melunturkan sinyal kepatuhannya.

---

## Status terhadap PRD

**Selesai:** Merge · Split · Compress · Edit PDF (menambah, menghapus isi, mengubah teks asli per baris) · OCR PDF · PDF to JPG · JPG to PDF · PDF ke Word/PowerPoint/Excel · Word/PowerPoint/Excel ke PDF · AI PDF dengan RAG · kolam 4 kunci Gemini · skema Supabase + RLS + pgvector · kuota · degradasi tanpa kredensial · 8 halaman konten

**Belum:** riwayat percakapan (`/riwayat`), halaman auth (`/masuk`), suite Playwright + axe di CI

**Perlu telaah:** keempat halaman legal berstatus draf dan menampilkan penanda status di halamannya — telaah hukum adalah butir terbuka Q4 pada PRD.

---

## Lisensi

[MIT](./LICENSE) — © 2026 Gideon Ivan.

Silakan dipakai, dipelajari, dan dikembangkan. Bila Anda menjalankan instans sendiri, siapkan kredensial Supabase dan Gemini Anda sendiri; tidak ada yang ikut di repo ini.
