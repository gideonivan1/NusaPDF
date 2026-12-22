'use client';

import { useEffect, useState } from 'react';
import { NusaError } from '@/lib/errors';
import type { ScanMode, SlideMode, WordResult } from '@/lib/office/convert';
import { useDocumentLoader } from '@/lib/hooks/useDocumentLoader';
import { useFileIntake } from '@/lib/hooks/useFileIntake';
import { useToolRun } from '@/lib/hooks/useToolRun';
import { pdfToExcel, pdfToPowerpoint, pdfToWord } from '@/lib/office/convert';
import { useQueue } from '@/lib/store/queue';
import { getTool, type ToolSlug } from '@/lib/tools';
import { formatCount, stripExtension } from '@/lib/utils';
import { FileQueueList } from '@/components/tools/FileQueueList';
import { PagePreviewGrid } from '@/components/tools/PagePreviewGrid';
import { RejectionNotice } from '@/components/tools/RejectionNotice';
import { ToolShell } from '@/components/tools/ToolShell';

type Target = 'word' | 'powerpoint' | 'excel';

const TARGETS: Record<
  Target,
  {
    slug: ToolSlug;
    extension: string;
    mime: string;
    runLabel: string;
    /** What survives the conversion, and what does not. Stated up front. */
    expectation: string;
    caveat: string;
  }
> = {
  word: {
    slug: 'pdf-to-word',
    extension: 'docx',
    mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    runLabel: 'Ubah jadi Word',
    expectation:
      'Setiap halaman disusun ulang di Word mengikuti tata letak aslinya: jenis dan ukuran huruf, spasi, perataan, daftar bernomor, tabel lengkap dengan sel gabungan dan arsiran, gambar pada posisinya, serta footer dan nomor halaman. Teksnya tetap bisa diedit.',
    caveat:
      'Yang dibawa sebagai gambar, bukan teks: halaman yang didominasi gambar seperti sampul, diagram, dan tulisan yang menempel di atas gambar. Pada hasil pindai, jenis dan ukuran huruf ditebak dari bentuknya, dan bacaannya bisa keliru: cocokkan angka dan nama sebelum dipakai.',
  },
  powerpoint: {
    slug: 'pdf-to-powerpoint',
    extension: 'pptx',
    mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    runLabel: 'Ubah jadi PowerPoint',
    expectation:
      'Setiap halaman menjadi satu slide. Pilih di atas apakah slide berisi gambar halaman atau teks yang bisa diedit.',
    caveat:
      'Mode gambar menjaga tampilan tetapi teksnya tidak bisa diedit; mode teks sebaliknya. Gambar di dalam PDF tidak ikut pada mode teks.',
  },
  excel: {
    slug: 'pdf-to-excel',
    extension: 'xlsx',
    mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    runLabel: 'Ubah jadi Excel',
    expectation:
      'Posisi teks di tiap halaman dianalisis untuk menebak batas kolom, lalu dituang jadi satu lembar per halaman.',
    caveat:
      'Paling akurat untuk tabel yang kolomnya rapi sejajar. Halaman berisi paragraf biasa akan jatuh menjadi satu kolom.',
  },
};

export function PdfToOfficeTool({ target }: { target: Target }) {
  const config = TARGETS[target];
  const tool = getTool(config.slug);

  const files = useQueue((s) => s.files);
  const { onFiles, rejections, dismissRejections } = useFileIntake(tool);
  const { state, run, cancel, reset } = useToolRun();

  const [slideMode, setSlideMode] = useState<SlideMode>('gambar');
  const [scanMode, setScanMode] = useState<ScanMode>('teks');
  const [markUncertain, setMarkUncertain] = useState(true);

  useDocumentLoader(files);

  // Reading scans takes long enough that people leave midway; the workers must stop.
  useEffect(() => cancel, [cancel]);

  const file = files.findLast((f) => f.status === 'ready') ?? null;
  const selected = file?.pages.filter((p) => p.selected) ?? [];
  const canRun = Boolean(file) && selected.length > 0 && state.phase !== 'running';

  const start = () =>
    void run(async (report, signal) => {
      if (!file) throw new NusaError('E_UNKNOWN', 'Tidak ada dokumen');

      const pageNumbers = selected.map((page) => page.index + 1);
      const progress = (done: number, total: number, label?: string) =>
        report(done, total, label);

      const word =
        target === 'word'
          ? await pdfToWord(file.localId, pageNumbers, { scans: scanMode, markUncertain, onProgress: progress, signal })
          : null;
      const blob = word
        ? word.blob
        : target === 'powerpoint'
          ? await pdfToPowerpoint(file.localId, pageNumbers, slideMode, progress)
          : await pdfToExcel(file.localId, pageNumbers, progress);

      return {
        outputs: [
          {
            fileName: `${stripExtension(file.file.name)}.${config.extension}`,
            blob: blob.type ? blob : new Blob([blob], { type: config.mime }),
          },
        ],
        originalBytes: file.file.size,
        note:
          `${formatCount(pageNumbers.length)} halaman dikonversi` +
          (word && word.words > 0 ? ` · ${formatCount(word.words)} kata dibaca dari hasil pindai` : ''),
        warning: word ? scanWarning(word, markUncertain) : undefined,
      };
    }, 'Menyiapkan dokumen…');

  return (
    <ToolShell
      tool={tool}
      run={state}
      onFiles={onFiles}
      onRun={start}
      onCancel={cancel}
      onReset={reset}
      canRun={canRun}
      blockedReason={file && selected.length === 0 ? 'Pilih minimal satu halaman' : undefined}
      runLabel={
        selected.length > 0
          ? `${config.runLabel} (${formatCount(selected.length)} halaman)`
          : config.runLabel
      }
      options={
        <div>
          {target === 'powerpoint' && (
            <div className="mb-7">
              <ChoiceList
                legend="Bentuk slide"
                name="slide-mode"
                value={slideMode}
                onChange={setSlideMode}
                options={[
                  {
                    value: 'gambar',
                    label: 'Gambar halaman',
                    hint: 'Tampilan persis seperti PDF aslinya, tetapi teksnya tidak bisa diedit.',
                  },
                  {
                    value: 'teks',
                    label: 'Teks yang bisa diedit',
                    hint: 'Judul dan poin jadi kotak teks. Tata letak asli tidak dipertahankan.',
                  },
                ]}
              />
              {/* Neither option is strictly better, and pretending otherwise
                  would set the wrong expectation for whichever they pick. */}
              <p className="mt-3 text-[13px] leading-snug text-slate">
                Tidak ada pilihan yang memberi keduanya sekaligus — itu memerlukan mesin tata
                letak yang tidak dimiliki peramban.
              </p>
            </div>
          )}

          {target === 'word' && (
            <div className="mb-7">
              <ChoiceList
                legend="Halaman hasil pindai"
                name="scan-mode"
                value={scanMode}
                onChange={setScanMode}
                options={[
                  {
                    value: 'teks',
                    label: 'Teks yang bisa diedit',
                    hint: 'Tulisannya dibaca dengan OCR di perangkat Anda. Perlu beberapa detik per halaman.',
                  },
                  {
                    value: 'gambar',
                    label: 'Gambar halaman',
                    hint: 'Tampilan persis seperti pindaiannya, tetapi teksnya tidak bisa diedit.',
                  },
                ]}
              />
              {scanMode === 'teks' && (
                <label className="mt-3 flex cursor-pointer items-start gap-3 px-4 text-[14px] leading-snug text-granite">
                  <input
                    type="checkbox"
                    checked={markUncertain}
                    onChange={(event) => setMarkUncertain(event.target.checked)}
                    className="mt-0.5 size-4 shrink-0 accent-[var(--color-ink)]"
                  />
                  Beri stabilo kuning pada kata yang bacaannya meragukan
                </label>
              )}
              <p className="mt-3 text-[13px] leading-snug text-slate">
                Hanya berlaku untuk halaman hasil pindai. Pemakaian pertama mengunduh mesin
                pembaca sekitar 6 MB.
              </p>
            </div>
          )}

          <h2 className="text-[17px] font-medium tracking-[-0.01em]">Cara kerjanya</h2>
          <p className="mt-3 text-[15px] leading-[1.45] text-granite">{config.expectation}</p>

          {/* Setting the limit before conversion, not after, is what stops the
              result feeling like a failure rather than a trade-off. */}
          <p className="mt-4 rounded-micro bg-white px-4 py-3 text-[14px] leading-[1.45] text-clay">
            {config.caveat}
          </p>

          {file && (
            <dl className="mt-6 flex flex-col gap-2 border-t border-dust/60 pt-5 text-[15px]">
              <div className="flex justify-between">
                <dt className="text-granite">Halaman terpilih</dt>
                <dd className="font-medium tabular-nums">{formatCount(selected.length)}</dd>
              </div>
            </dl>
          )}
        </div>
      }
    >
      <RejectionNotice rejections={rejections} onDismiss={dismissRejections} />
      <FileQueueList files={files} />

      {file && (
        <div className="mt-10">
          <PagePreviewGrid file={file} rotatable={false} />
        </div>
      )}
    </ToolShell>
  );
}

function scanWarning({ scannedPages, words, doubtful }: WordResult, marked: boolean): string | undefined {
  if (scannedPages === 0) return undefined;
  if (words === 0) {
    return 'Tulisan di halaman hasil pindai tidak terbaca, jadi halamannya dibawa sebagai gambar.';
  }
  if (doubtful > words / 2) {
    return 'Sebagian besar kata sulit dibaca. Bila halamannya menyamping atau terbalik, putar dulu di alat OCR PDF, lalu ubah hasilnya ke Word.';
  }
  if (doubtful > 0) {
    return `${formatCount(doubtful)} kata mungkin keliru${marked ? ' dan diberi stabilo kuning di Word' : ''}. Periksa kembali angka dan nama yang penting.`;
  }
  return undefined;
}

function ChoiceList<Value extends string>({
  legend,
  name,
  value,
  onChange,
  options,
}: {
  legend: string;
  name: string;
  value: Value;
  onChange: (value: Value) => void;
  options: { value: Value; label: string; hint: string }[];
}) {
  return (
    <fieldset>
      <legend className="text-[17px] font-medium tracking-[-0.01em]">{legend}</legend>
      <div className="mt-4 flex flex-col gap-1.5">
        {options.map((option) => (
          <label
            key={option.value}
            className={`cursor-pointer rounded-micro px-4 py-3 transition-colors ${
              value === option.value ? 'bg-white shadow-nav' : 'hover:bg-white/60'
            }`}
          >
            <span className="flex items-start gap-3">
              <input
                type="radio"
                name={name}
                checked={value === option.value}
                onChange={() => onChange(option.value)}
                className="mt-1 size-4 shrink-0 accent-[var(--color-ink)]"
              />
              <span className="min-w-0">
                <span className="block text-[15px] font-medium">{option.label}</span>
                <span className="mt-0.5 block text-[13px] leading-snug text-slate">{option.hint}</span>
              </span>
            </span>
          </label>
        ))}
      </div>
    </fieldset>
  );
}
