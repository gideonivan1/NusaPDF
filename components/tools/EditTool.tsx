'use client';

import { useCallback, useEffect, useMemo, useReducer, useRef, useState } from 'react';
import { nanoid } from 'nanoid';
import { ChevronLeft, ChevronRight, FileText, ZoomIn, ZoomOut } from 'lucide-react';
import type { ErasedPage } from '@/lib/edit/erase/areas';
import { lettersMissing, loadFont, metricsOf } from '@/lib/edit/fonts';
import { type ImageAsset, isImage, takeImage, withoutGround } from '@/lib/edit/images';
import { boxOf, fontFile, toInk } from '@/lib/edit/ink';
import type { Hold, TextLine } from '@/lib/edit/retype/lines';
import { compose } from '@/lib/edit/retype/compose';
import { textOf } from '@/lib/edit/retype/lines';
import { editReducer, isVisible, keepOnPage, type Mark, moveMark, NO_EDITS, type Point, type RetypeMark, stacked, textTag } from '@/lib/edit/marks';
import { type EditTool as Tool, FIRST_PEN, type Pen } from '@/lib/edit/pen';
import type { PageGeometry } from '@/lib/edit/geometry';
import type { PageOfLines } from '@/lib/edit/retype';
import type { InkedPage } from '@/lib/edit/write';
import { NusaError, toErrorCode } from '@/lib/errors';
import { useDocumentLoader } from '@/lib/hooks/useDocumentLoader';
import { useFileIntake } from '@/lib/hooks/useFileIntake';
import { useToolRun } from '@/lib/hooks/useToolRun';
import { countPdfPages, editPdf, forgetLetters } from '@/lib/pdf/client';
import { getLoadedDocument, pageGeometry, withDocument } from '@/lib/pdf/render';
import { useQueue } from '@/lib/store/queue';
import { getTool } from '@/lib/tools';
import { formatCount, stripExtension, truncateMiddle } from '@/lib/utils';
import { MarkOptions } from '@/components/edit/MarkOptions';
import { PageStage } from '@/components/edit/PageStage';
import { Toolbar } from '@/components/edit/Toolbar';
import { FileQueueList } from '@/components/tools/FileQueueList';
import { RejectionNotice } from '@/components/tools/RejectionNotice';
import { ToolShell } from '@/components/tools/ToolShell';
import { Button, IconButton } from '@/components/ui/Button';

const tool = getTool('edit');
const ZOOMS = [1, 1.5, 2, 3];
/** After these the next press of the mouse makes another one. */
const LASTING: Tool[] = ['ink', 'highlight', 'erase'];
const NO_LINES: TextLine[] = [];

export function EditTool() {
  const files = useQueue((s) => s.files);
  const clearQueue = useQueue((s) => s.clear);
  const setFileError = useQueue((s) => s.setFileError);
  const { onFiles, rejections, dismissRejections } = useFileIntake(tool);
  const { state: runState, run, cancel, reset } = useToolRun();

  useDocumentLoader(files);
  const file = files.findLast((one) => one.status === 'ready') ?? null;
  const localId = file?.localId ?? null;
  const pageCount = file?.pages.length ?? 0;

  const [edits, dispatch] = useReducer(editReducer, NO_EDITS);
  const marks = useMemo(() => (edits.file === localId ? edits.marks : []), [edits, localId]);

  const [active, setActive] = useState<Tool>('select');
  const [pen, setPen] = useState<Pen>(FIRST_PEN);
  const [selectedId, setSelected] = useState<string | null>(null);
  const [editing, setEditing] = useState<string | null>(null);
  const [place, setPlace] = useState<{ file: string | null; page: number }>({ file: null, page: 0 });
  const [zoom, setZoom] = useState(1);
  const [images, setImages] = useState<ReadonlyMap<string, ImageAsset>>(new Map());
  const [imageError, setImageError] = useState(false);
  const [signed, setSigned] = useState<string | null>(null);
  const [attached, setAttached] = useState<string | null>(null);
  const [missing, setMissing] = useState<string[]>([]);
  /** What the page says itself, once that has been read. */
  const [read, setRead] = useState<{ key: string; lines: TextLine[] } | null>(null);
  // Text is measured with its font, and drawn anew once that has arrived.
  const [, setFontsLoaded] = useState(0);

  const stage = useRef<HTMLDivElement>(null);
  const page = place.file === localId ? place.page : 0;
  const goTo = (next: number) => {
    setPlace({ file: localId, page: Math.min(pageCount - 1, Math.max(0, next)) });
    setSelected(null);
    setEditing(null);
    // From far down one page to the start of the other.
    const start = stage.current;
    if (start && start.getBoundingClientRect().top < parseFloat(getComputedStyle(start).scrollMarginTop)) start.scrollIntoView({ behavior: 'instant', block: 'start' });
  };
  const [geometry, setGeometry] = useState<{ key: string; value: PageGeometry } | null>(null);
  const pageKey = `${localId}/${page}`;
  const shown = geometry?.key === pageKey ? geometry.value : null;

  const onPage = stacked(marks.filter((mark) => mark.page === page));
  // A step undone may have taken it along.
  const selected = onPage.find((mark) => mark.id === selectedId) ?? null;
  const visible = stacked(marks.filter(isVisible));
  const taken = new Set(onPage.flatMap((mark) => (mark.kind === 'retype' ? [mark.line.id] : [])));
  const lines = read?.key === pageKey ? read.lines : NO_LINES;
  const erases = visible.some((mark) => mark.kind === 'erase');
  const canRun = Boolean(file) && visible.length > 0 && runState.phase !== 'running';

  /* ---------------------------------------------------------- the file */

  useEffect(() => {
    if (!localId) return;
    let live = true;
    pageGeometry(localId, page + 1)
      .then((value) => live && setGeometry({ key: `${localId}/${page}`, value }))
      .catch((error) => live && setFileError(localId, toErrorCode(error)));
    return () => {
      live = false;
    };
  }, [localId, page, setFileError]);

  // The engine that saves is stricter than the one that shows. Better to hear
  // that a file cannot be saved now than after an hour of editing it.
  const source = file?.file;
  useEffect(() => {
    if (!localId || !source) return;
    let live = true;
    void (async () => {
      const buffer = await source.arrayBuffer();
      if (live && holds(new Uint8Array(buffer), '/ByteRange')) setSigned(localId);
      const { doc } = await getLoadedDocument(localId);
      if ((await doc.getAttachments().catch(() => null)) && live) setAttached(localId);
      try {
        await countPdfPages(buffer);
      } catch (error) {
        if (live) setFileError(localId, toErrorCode(error));
      }
    })();
    return () => {
      live = false;
    };
  }, [localId, source, setFileError]);

  // The lines of a page are looked for when there is a tool to change them with.
  const typing = active === 'text';
  useEffect(() => {
    if (!localId || !source || !shown || !typing || read?.key === pageKey) return;
    let live = true;
    void import('@/lib/edit/retype')
      .then(({ linesOfPage }) => linesOfPage(localId, source, page, shown))
      .catch(() => [])
      .then((found) => live && setRead({ key: pageKey, lines: found }));
    return () => {
      live = false;
    };
  }, [localId, source, shown, typing, page, pageKey, read]);
  useEffect(() => forgetLetters, [localId]);

  // Pictures live as long as this page does, for undoing may bring one back.
  const imagesNow = useRef(images);
  useEffect(() => {
    imagesNow.current = images;
  }, [images]);
  useEffect(
    () => () => {
      for (const image of imagesNow.current.values()) URL.revokeObjectURL(image.url);
    },
    [],
  );

  const unsaved = marks.length > 0 && runState.phase !== 'done';
  useEffect(() => {
    if (!unsaved) return;
    const warn = (event: BeforeUnloadEvent) => event.preventDefault();
    window.addEventListener('beforeunload', warn);
    return () => window.removeEventListener('beforeunload', warn);
  }, [unsaved]);

  /* ---------------------------------------------------------- the fonts */

  const retyped = marks.filter((mark) => mark.kind === 'retype');
  const fonts = [...new Set([...marks.filter((mark) => mark.kind === 'text').map(fontFile), ...retyped.flatMap(({ line }) => Object.values(line.fonts).map(({ file: name }) => name)), ...(active === 'text' ? [fontFile(pen)] : [])])].sort().join(' ');
  useEffect(() => {
    if (!fonts) return;
    let live = true;
    void Promise.allSettled(fonts.split(' ').map(loadFont)).then(() => live && setFontsLoaded((count) => count + 1));
    return () => {
      live = false;
    };
  }, [fonts]);

  // A letter the document's font seems to lack may be on another page.
  const wanted = JSON.stringify(
    retyped.flatMap((mark) => compose(mark.line, mark.text, mark.hold, metricsOf).lacking),
  );
  useEffect(() => {
    if (!localId || wanted === '[]') return;
    const abort = new AbortController();
    // Not at every key.
    const timer = window.setTimeout(() => {
      void import('@/lib/edit/retype')
        .then(({ seekLetters }) => seekLetters(localId, page, JSON.parse(wanted), abort.signal))
        .catch(() => {})
        .then(() => !abort.signal.aborted && setFontsLoaded((count) => count + 1));
    }, 400);
    return () => {
      window.clearTimeout(timer);
      abort.abort();
    };
  }, [localId, page, wanted]);

  const set = selected?.kind === 'retype' ? compose(selected.line, selected.text, selected.hold, metricsOf) : null;
  const words = selected?.kind === 'text' ? selected.text : set ? set.glyphs.flatMap(({ file: name, text }) => (name ? [text] : [])).join('') : '';
  const wordsFont = selected?.kind === 'text' ? fontFile(selected) : (set?.glyphs.find(({ file: name }) => name)?.file ?? '');
  useEffect(() => {
    let live = true;
    void (words ? lettersMissing(words, wordsFont) : Promise.resolve([])).catch(() => []).then((letters) => live && setMissing(letters));
    return () => {
      live = false;
    };
  }, [words, wordsFont]);

  /* ---------------------------------------------------------- changes */

  const change = useCallback((to: (marks: Mark[]) => Mark[], tag?: string) => localId && dispatch({ type: 'change', file: localId, change: to, tag }), [localId]);
  const update = (id: string, to: (mark: Mark) => Mark, tag?: string) => change((all) => all.map((mark) => (mark.id === id ? to(mark) : mark)), tag);

  const add = (mark: Mark, tag?: string) => {
    change((all) => [...all, mark], tag);
    if (!LASTING.includes(active)) {
      setActive('select');
      setSelected(mark.id);
    }
  };

  const retype = (line: TextLine) => {
    const id = nanoid(8);
    change((all) => [...all, { kind: 'retype', id, page, line, text: textOf(line), hold: line.hold, x: 0, y: 0 }], textTag(id));
    setSelected(id);
    setEditing(id);
  };
  const empty = (id: string) => {
    setEditing(null);
    update(id, (mark) => (mark.kind === 'retype' ? { ...mark, text: '' } : mark));
  };

  const remove = (id: string) => {
    change((all) => all.filter((mark) => mark.id !== id));
    setSelected(null);
    setEditing(null);
  };

  const undo = () => {
    setEditing(null);
    dispatch({ type: 'undo' });
  };
  const redo = () => {
    setEditing(null);
    dispatch({ type: 'redo' });
  };

  const onPen = (part: Partial<Pen>, tag: string) => {
    setPen((old) => ({ ...old, ...part }));
    if (selected) update(selected.id, (mark) => restyled(mark, part), `${tag}:${selected.id}`);
  };

  const duplicate = () => {
    if (!selected || !shown) return;
    const copy = { ...moveMark(selected, 12, 12), id: nanoid(8) } as Mark;
    change((all) => [...all, keepOnPage(copy, boxOf(copy, metricsOf), shown)]);
    setSelected(copy.id);
  };

  const onEveryPage = async () => {
    if (!selected || !localId) return;
    const copies: Mark[] = [];
    for (let other = 0; other < pageCount; other++) {
      if (other === selected.page) continue;
      const copy = { ...selected, id: nanoid(8), page: other } as Mark;
      // Pages may differ in size.
      copies.push(keepOnPage(copy, boxOf(copy, metricsOf), await pageGeometry(localId, other + 1)));
    }
    change((all) => [...all, ...copies]);
  };

  const addImages = useCallback(
    async (incoming: File[], at?: Point) => {
      if (!shown || incoming.length === 0) return;
      setImageError(false);
      for (const [index, one] of incoming.entries()) {
        try {
          const asset = await takeImage(one);
          setImages((old) => new Map(old).set(asset.id, asset));
          // As large as at 96 dots to the inch, but never most of the page.
          const fit = Math.min(0.75, (shown.width * 0.4) / asset.width, (shown.height * 0.4) / asset.height);
          const [w, h] = [asset.width * fit, asset.height * fit];
          const middle = at ?? { x: shown.width / 2, y: shown.height / 2 };
          const mark: Mark = { kind: 'image', id: nanoid(8), page, image: asset.id, x: middle.x - w / 2 + index * 12, y: middle.y - h / 2 + index * 12, w, h };
          change((all) => [...all, keepOnPage(mark, mark, shown)]);
          setActive('select');
          setSelected(mark.id);
        } catch {
          setImageError(true);
        }
      }
    },
    [shown, page, change],
  );

  useEffect(() => {
    const onPaste = (event: ClipboardEvent) => {
      const pasted = Array.from(event.clipboardData?.files ?? []).filter(isImage);
      if (pasted.length === 0) return;
      event.preventDefault();
      void addImages(pasted);
    };
    window.addEventListener('paste', onPaste);
    return () => window.removeEventListener('paste', onPaste);
  }, [addImages]);

  const picture = selected?.kind === 'image' ? images.get(selected.image) : undefined;
  const clearGround = async (clear: boolean) => {
    if (!picture || !selected) return;
    let next = clear ? [...images.values()].find((one) => one.source === picture.id)?.id : picture.source;
    if (clear && !next) {
      const made = await withoutGround(picture);
      setImages((old) => new Map(old).set(made.id, made));
      next = made.id;
    }
    if (next) update(selected.id, (mark) => (mark.kind === 'image' ? { ...mark, image: next } : mark));
  };

  const replaceFile = () => {
    if (unsaved && !window.confirm('Ganti berkas? Yang sudah diedit akan hilang.')) return;
    setSelected(null);
    setEditing(null);
    setActive('select');
    clearQueue();
  };

  /* ---------------------------------------------------------- saving */

  const start = () =>
    void run(async (report) => {
      if (!file) throw new NusaError('E_UNKNOWN', 'Tidak ada dokumen');
      setEditing(null);
      report(0, 1);

      // With the fonts there, every line is where it will be drawn.
      const files = [...new Set(visible.filter((mark) => mark.kind === 'text').map(fontFile))];
      const loaded = await Promise.all(files.map(async (name) => [name, (await loadFont(name)).data] as const));

      const pages: InkedPage[] = [];
      const erased: ErasedPage[] = [];
      const changed: PageOfLines[] = [];
      for (const index of [...new Set(visible.map((mark) => mark.page))].sort((a, b) => a - b)) {
        const geometry = await pageGeometry(file.localId, index + 1);
        const own = visible.flatMap((mark): RetypeMark[] => (mark.page === index && mark.kind === 'retype' ? [mark] : []));
        if (own.length > 0) changed.push({ index, geometry, marks: own });
        const ink = visible.filter((mark) => mark.page === index && mark.kind !== 'retype').flatMap((mark) => toInk(mark, metricsOf));
        if (ink.length > 0) pages.push({ index, geometry, ink });
        const areas = visible.flatMap((mark) => (mark.page === index && mark.kind === 'erase' ? [mark] : []));
        if (areas.length > 0) erased.push({ index, geometry, areas });
      }
      const used = new Set(visible.flatMap((mark) => (mark.kind === 'image' ? [mark.image] : [])));
      const pictures = [...used].map((id) => [id, { data: images.get(id)!.data, type: images.get(id)!.type }] as const);

      let bytes = new Uint8Array(await file.file.arrayBuffer());
      let pictured: number[] = [];
      if (changed.length > 0) {
        const { retypeContent } = await import('@/lib/edit/retype');
        bytes = (await retypeContent(file.localId, bytes, changed, report)).slice();
      }
      if (erased.length > 0) {
        const { eraseContent } = await import('@/lib/edit/erase');
        const { doc, OPS } = await getLoadedDocument(file.localId);
        const source = bytes;
        const done = await (changed.length > 0 ? withDocument(source, (now) => eraseContent(now, OPS, source, erased, report)) : eraseContent(doc, OPS, source, erased, report));
        bytes = done.bytes.slice();
        pictured = done.pictured;
      }

      if (pages.length > 0) bytes = (await editPdf(bytes.buffer, pages, { fonts: Object.fromEntries(loaded), images: Object.fromEntries(pictures) }, (done, total) => report(done, total, 'Menyimpan halaman…'))).slice();
      return {
        outputs: [{ fileName: `${stripExtension(file.file.name)}_diedit.pdf`, blob: new Blob([bytes as BlobPart], { type: 'application/pdf' }) }],
        note: noteOf(visible, pictured),
      };
    }, 'Membaca dokumen…');

  const changedPages = [...new Set(visible.map((mark) => mark.page))].sort((a, b) => a - b);

  return (
    <ToolShell
      tool={tool}
      run={runState}
      onFiles={(incoming) => onFiles(incoming.slice(0, 1))}
      onRun={start}
      onCancel={cancel}
      onReset={() => {
        setSelected(null);
        setActive('select');
        reset();
      }}
      onBack={reset}
      canRun={canRun}
      blockedReason={file ? 'Belum ada yang diedit' : undefined}
      runLabel="Simpan PDF"
      single={{ undo, redo }}
      options={
        file && (
          <>
            <MarkOptions
              tool={active}
              pen={selected ? penOf(selected, pen) : pen}
              selected={selected}
              missing={missing}
              lacking={[...new Set(set?.lacking.flatMap(({ letters }) => letters))]}
              overflowing={Boolean(selected?.kind === 'retype' && shown && runsOff(selected, shown))}
              pageNote={typing ? (read?.key !== pageKey ? 'Membaca tulisan di halaman ini…' : read.lines.length === 0 ? 'Di halaman ini tidak ada tulisan yang bisa diubah.' : undefined) : undefined}
              cleared={Boolean(picture?.source)}
              manyPages={pageCount > 1}
              onPen={onPen}
              onClear={(clear) => void clearGround(clear)}
              onDuplicate={duplicate}
              onEveryPage={() => void onEveryPage()}
              onRemove={() => selected && remove(selected.id)}
              onHold={(hold: Hold) => selected && update(selected.id, (mark) => (mark.kind === 'retype' ? { ...mark, hold } : mark))}
              onEmpty={() => selected && empty(selected.id)}
            />
            {changedPages.length > 0 && pageCount > 1 && (
              <div className="mt-6 border-t border-dust/70 pt-5">
                <p className="text-[14px] font-medium">Halaman yang diedit</p>
                <div className="mt-2.5 flex max-h-32 flex-wrap gap-1.5 overflow-y-auto">
                  {changedPages.map((index) => (
                    <button
                      key={index}
                      type="button"
                      onClick={() => goTo(index)}
                      aria-current={index === page ? 'page' : undefined}
                      className={`h-9 min-w-9 rounded-micro px-2 text-[14px] tabular-nums transition-colors ${index === page ? 'bg-ink text-canvas' : 'bg-white hover:bg-canvas'}`}
                    >
                      {index + 1}
                    </button>
                  ))}
                </div>
              </div>
            )}
            {erases && attached === localId && (
              <p className="mt-6 rounded-micro bg-signal/[0.08] px-4 py-3 text-[14px] leading-snug text-clay">
                PDF ini membawa berkas lampiran. Hapus isi tidak menyentuh isi lampirannya.
              </p>
            )}
            {signed === localId && (
              <p className="mt-6 rounded-micro bg-signal/[0.08] px-4 py-3 text-[14px] leading-snug text-clay">
                PDF ini bertanda tangan elektronik. Setelah diedit, tanda tangan itu tidak sah lagi.
              </p>
            )}
          </>
        )
      }
    >
      <RejectionNotice rejections={rejections} onDismiss={dismissRejections} />

      {!file && <FileQueueList files={files} />}

      {file && (
        <>
          <div className="mb-5 flex items-center justify-between gap-4">
            <p className="flex min-w-0 items-center gap-2.5 text-[15px]">
              <FileText aria-hidden className="size-4 shrink-0 text-slate" />
              <span className="truncate">{truncateMiddle(file.file.name, 48)}</span>
            </p>
            <Button variant="secondary" size="sm" onClick={replaceFile}>
              Ganti berkas
            </Button>
          </div>

          <div className="sticky top-24 z-20 lg:top-28">
            <Toolbar
              tool={active}
              onTool={(next) => {
                setActive(next);
                if (next !== 'select') setSelected(null);
              }}
              onImages={(chosen) => void addImages(chosen)}
              undo={edits.file === localId && edits.past.length > 0 ? undo : undefined}
              redo={edits.file === localId && edits.future.length > 0 ? redo : undefined}
            />
          </div>

          {imageError && (
            <p role="alert" className="mt-4 rounded-micro bg-signal/[0.08] px-4 py-3 text-[14px] text-clay">
              Gambar itu tidak dapat dibuka. Pakai berkas JPG, PNG, atau WebP.
            </p>
          )}

          <div ref={stage} className="mt-4 scroll-mt-56 lg:scroll-mt-52">
            {shown ? (
              <PageStage
                localId={file.localId}
                page={page}
                geometry={shown}
                zoom={zoom}
                marks={onPage}
                lines={lines.filter((line) => !taken.has(line.id))}
                imageUrl={(image) => images.get(image)?.url}
                tool={active}
                pen={pen}
                selected={selected?.id ?? null}
                editing={editing}
                onSelect={setSelected}
                onEdit={(id) => {
                  setEditing(id);
                  setSelected(id);
                }}
                onAdd={add}
                onUpdate={update}
                onRemove={(id) => (selected?.kind === 'retype' ? empty(id) : remove(id))}
                onRetype={retype}
                onLeaveText={(id) => {
                  setEditing((now) => (now === id ? null : now));
                  const left = marks.find((mark) => mark.id === id);
                  if (left && !isVisible(left)) dispatch({ type: 'discard', file: file.localId, id });
                }}
                onDropImages={(dropped, at) => void addImages(dropped, at)}
              />
            ) : (
              <div className="aspect-[3/4] animate-pulse rounded-micro bg-white/60" aria-hidden />
            )}
          </div>

          {/* Within reach however far down the page one is. */}
          <div className="pointer-events-none sticky bottom-4 z-20 mt-4 flex justify-center">
            <div role="group" aria-label="Halaman dan tampilan" className="pointer-events-auto flex items-center gap-1 rounded-btn bg-lifted p-1 shadow-nav ring-1 ring-dust/60 sm:gap-4 sm:px-2">
              <div className="flex items-center">
                <IconButton label="Halaman sebelumnya" onClick={() => goTo(page - 1)} disabled={page === 0}>
                  <ChevronLeft aria-hidden className="size-5" />
                </IconButton>
                <label className="flex items-center gap-2 text-[15px] tabular-nums">
                  <span className="sr-only">Halaman</span>
                  <input
                    key={page}
                    type="text"
                    inputMode="numeric"
                    defaultValue={page + 1}
                    onBlur={(event) => {
                      const wanted = parseInt(event.target.value, 10);
                      if (wanted >= 1 && wanted <= pageCount && wanted !== page + 1) goTo(wanted - 1);
                      else event.target.value = String(page + 1);
                    }}
                    onKeyDown={(event) => event.key === 'Enter' && !event.ctrlKey && event.currentTarget.blur()}
                    className="h-10 w-14 rounded-micro border border-ink/50 bg-white text-center"
                  />
                  dari {formatCount(pageCount)}
                </label>
                <IconButton label="Halaman berikutnya" onClick={() => goTo(page + 1)} disabled={page >= pageCount - 1}>
                  <ChevronRight aria-hidden className="size-5" />
                </IconButton>
              </div>
              <div className="flex items-center">
                <IconButton label="Perkecil tampilan" onClick={() => setZoom(ZOOMS[ZOOMS.indexOf(zoom) - 1])} disabled={zoom === ZOOMS[0]}>
                  <ZoomOut aria-hidden className="size-5" />
                </IconButton>
                <span className="w-12 text-center text-[14px] text-slate tabular-nums">{zoom * 100}%</span>
                <IconButton label="Perbesar tampilan" onClick={() => setZoom(ZOOMS[ZOOMS.indexOf(zoom) + 1])} disabled={zoom === ZOOMS[ZOOMS.length - 1]}>
                  <ZoomIn aria-hidden className="size-5" />
                </IconButton>
              </div>
            </div>
          </div>
        </>
      )}
    </ToolShell>
  );
}

/** Whether a changed line has got too long for its page. */
function runsOff(mark: RetypeMark, page: PageGeometry): boolean {
  const box = boxOf(mark, metricsOf);
  return box.x < 0 || box.y < 0 || box.x + box.w > page.width || box.y + box.h > page.height;
}

function noteOf(marks: Mark[], pictured: number[]): string {
  const count = (kind: Mark['kind']) => marks.filter((mark) => mark.kind === kind).length;
  const [lines, areas] = [count('retype'), count('erase')];
  const added = marks.length - lines - areas;
  const parts = [lines > 0 && `${formatCount(lines)} baris diubah`, areas > 0 && `isi di ${formatCount(areas)} area dihapus`, added > 0 && `${formatCount(added)} tambahan`].filter(Boolean);
  const text = `${parts.join(', ').replace(/, (?=[^,]*$)/, ' dan ')} di ${formatCount(new Set(marks.map((mark) => mark.page)).size)} halaman`;
  const turned = pictured.map((index) => index + 1).sort((a, b) => a - b).join(', ');
  return `${text[0].toUpperCase()}${text.slice(1)}.${turned ? ` Halaman ${turned} menjadi gambar, karena isinya tidak bisa dihapus sebagian dengan pasti. Teksnya tidak bisa disalin lagi.` : ''}`;
}

/** The options of a mark, over those that only others have. */
function penOf(mark: Mark, pen: Pen): Pen {
  switch (mark.kind) {
    case 'text': {
      const { font, bold, italic, size, align, color } = mark;
      return { ...pen, font, bold, italic, size, align, color };
    }
    case 'highlight':
      return { ...pen, marker: mark.color };
    case 'erase':
      return { ...pen, cover: mark.color };
    case 'rect':
    case 'ellipse':
      return { ...pen, stroke: mark.stroke ?? pen.stroke, width: mark.width, fill: mark.fill };
    case 'image':
    case 'retype':
      return pen;
    default:
      return { ...pen, stroke: mark.stroke, width: mark.width };
  }
}

function restyled(mark: Mark, { font, bold, italic, size, align, color, stroke, width, fill, marker, cover }: Partial<Pen>): Mark {
  const given = <T extends object>(values: T) => Object.fromEntries(Object.entries(values).filter(([, value]) => value !== undefined));
  switch (mark.kind) {
    case 'text':
      return { ...mark, ...given({ font, bold, italic, size, align, color }) };
    case 'highlight':
      return { ...mark, ...given({ color: marker }) };
    case 'erase':
      return { ...mark, ...given({ color: cover }) };
    case 'rect':
    case 'ellipse':
      return { ...mark, ...given({ stroke, width, fill }) };
    case 'image':
    case 'retype':
      return mark;
    default:
      return { ...mark, ...given({ stroke, width }) };
  }
}

/** Whether a file has some plain letters in it. */
function holds(bytes: Uint8Array, words: string): boolean {
  const codes = [...words].map((letter) => letter.charCodeAt(0));
  for (let at = bytes.indexOf(codes[0]); at !== -1; at = bytes.indexOf(codes[0], at + 1)) {
    if (codes.every((code, offset) => bytes[at + offset] === code)) return true;
  }
  return false;
}
