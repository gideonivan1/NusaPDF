'use client';

import { useEffect } from 'react';
import { NusaError } from '@/lib/errors';
import { useDocumentLoader } from '@/lib/hooks/useDocumentLoader';
import { useFileIntake } from '@/lib/hooks/useFileIntake';
import { useToolRun } from '@/lib/hooks/useToolRun';
import { recognizePages } from '@/lib/ocr/client';
import { addTextLayer } from '@/lib/pdf/client';
import { selectedPageCount, useQueue } from '@/lib/store/queue';
import { getTool } from '@/lib/tools';
import { formatCount, stripExtension } from '@/lib/utils';
import { FileQueueList } from '@/components/tools/FileQueueList';
import { PagePreviewGrid } from '@/components/tools/PagePreviewGrid';
import { RejectionNotice } from '@/components/tools/RejectionNotice';
import { ToolShell } from '@/components/tools/ToolShell';

const tool = getTool('ocr-pdf');

export function OcrTool() {
  const files = useQueue((s) => s.files);
  const { onFiles, rejections, dismissRejections } = useFileIntake(tool);
  const { state, run, cancel, reset } = useToolRun();

  useDocumentLoader(files);

  // Reading takes long enough that people leave midway; the workers must stop.
  useEffect(() => cancel, [cancel]);

  const ready = files.filter((f) => f.status === 'ready');
  const selected = selectedPageCount(ready);
  const canRun = selected > 0 && state.phase !== 'running';

  const start = () =>
    void run(async (report, signal) => {
      const { pages, skipped } = await recognizePages(
        ready.flatMap((file) =>
          file.pages
            .filter((page) => page.selected)
            .map((page) => ({ id: file.localId, pageIndex: page.index, rotation: page.rotation })),
        ),
        { signal, onProgress: (done, label) => report(done, 1, label) },
      );
      if (pages.length === 0) throw new NusaError('E_OCR_NOT_NEEDED');

      const outputs = [];
      for (const file of ready) {
        const layers = pages.filter((page) => page.id === file.localId);
        if (layers.length === 0) continue;
        const bytes = await addTextLayer(
          await file.file.arrayBuffer(),
          layers.map(({ pageIndex, lines }) => ({ pageIndex, lines })),
          file.pages.map((page) => page.rotation),
        );
        outputs.push({
          fileName: `${stripExtension(file.file.name)}_ocr.pdf`,
          blob: new Blob([bytes as BlobPart], { type: 'application/pdf' }),
        });
      }

      const words = pages.flatMap((page) => page.lines.flat());
      const doubtful = words.filter((word) => word.uncertain).length;

      return {
        outputs,
        archiveName: 'nusapdf_ocr',
        note:
          `${formatCount(words.length)} kata terbaca di ${formatCount(pages.length)} halaman` +
          (skipped > 0 ? ` · ${formatCount(skipped)} halaman dilewati karena sudah berisi teks` : ''),
        warning: warningFor(words.length, doubtful),
      };
    }, 'Memeriksa halaman…');

  return (
    <ToolShell
      tool={tool}
      run={state}
      onFiles={onFiles}
      onRun={start}
      onCancel={cancel}
      onReset={reset}
      canRun={canRun}
      blockedReason={ready.length > 0 && selected === 0 ? 'Pilih minimal satu halaman' : undefined}
      runLabel={selected > 0 ? `Baca teks ${formatCount(selected)} halaman` : 'Baca teks'}
      options={
        <div className="text-[15px] leading-[1.5] text-granite">
          <h2 className="text-[17px] font-medium tracking-[-0.01em] text-ink">Yang Anda dapatkan</h2>
          <p className="mt-3">
            PDF yang tampilannya sama persis, tetapi teksnya bisa dicari, diseleksi, dan
            disalin. Halaman yang sudah berisi teks dibiarkan apa adanya.
          </p>
          <p className="mt-3">
            Bila ada halaman yang menyamping atau terbalik, putar dulu lewat tombol di
            pratinjaunya sampai tulisannya tegak.
          </p>
          <p className="mt-5 text-[13px] leading-snug text-slate">
            Hasil baca bisa keliru, terutama pada angka, nama, dan huruf kecil. Cocokkan
            dengan pindaiannya sebelum dipakai. Tulisan tangan belum didukung.
          </p>
          <p className="mt-3 text-[13px] leading-snug text-slate">
            Pemakaian pertama mengunduh mesin pembaca sekitar 6 MB. Tiap halaman perlu
            beberapa detik; tabel yang padat dan ponsel lebih lama.
          </p>
        </div>
      }
    >
      <RejectionNotice rejections={rejections} onDismiss={dismissRejections} />
      <FileQueueList files={files} />

      {ready.map((file) => (
        <div key={file.localId} className="mt-10">
          <PagePreviewGrid file={file} />
        </div>
      ))}
    </ToolShell>
  );
}

function warningFor(words: number, doubtful: number): string | undefined {
  if (words === 0) {
    return 'Tidak ada tulisan yang terbaca. Pastikan halamannya tegak dan pindaiannya cukup jelas.';
  }
  if (doubtful > words / 2) {
    return 'Sebagian besar kata sulit dibaca. Bila halamannya menyamping atau terbalik, putar dulu lewat tombol di pratinjau, lalu ulangi.';
  }
  if (doubtful > 0) {
    return `${formatCount(doubtful)} kata dibaca berbeda oleh dua model kami, jadi mungkin keliru. Periksa kembali angka dan nama yang penting.`;
  }
  return undefined;
}
