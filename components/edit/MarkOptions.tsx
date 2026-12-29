'use client';

import { AlignCenter, AlignJustify, AlignLeft, AlignRight, Bold, Copy, Files, Italic, type LucideIcon, RotateCcw, Trash2 } from 'lucide-react';
import type { Align, FontName, Mark } from '@/lib/edit/marks';
import type { Hold } from '@/lib/edit/retype/lines';
import type { EditTool, Pen } from '@/lib/edit/pen';
import { cn } from '@/lib/utils';

const FONTS: { value: FontName; label: string }[] = [
  { value: 'sans', label: 'Arial' },
  { value: 'serif', label: 'Times New Roman' },
  { value: 'carlito', label: 'Calibri' },
  { value: 'mono', label: 'Courier New' },
];

const INKS = [
  { value: '#000000', label: 'Hitam' },
  { value: '#1f4fbf', label: 'Biru' },
  { value: '#c62828', label: 'Merah' },
  { value: '#1b7a3d', label: 'Hijau' },
  { value: '#ffffff', label: 'Putih' },
];

const MARKERS = [
  { value: '#ffe94d', label: 'Kuning' },
  { value: '#a5f08a', label: 'Hijau' },
  { value: '#8fdcff', label: 'Biru' },
  { value: '#ffb3d1', label: 'Merah muda' },
];

const ALIGNS: { value: Align; label: string; icon: LucideIcon }[] = [
  { value: 'left', label: 'Rata kiri', icon: AlignLeft },
  { value: 'center', label: 'Rata tengah', icon: AlignCenter },
  { value: 'right', label: 'Rata kanan', icon: AlignRight },
];

const HOLDS: { value: Hold; label: string; icon: LucideIcon }[] = [...ALIGNS, { value: 'both', label: 'Rata kanan-kiri', icon: AlignJustify }];

export const SIZE_RANGE = { least: 4, most: 200 };

const TITLES: Record<EditTool | 'image' | 'retype', string> = {
  select: 'Edit',
  text: 'Teks',
  retype: 'Teks asli',
  image: 'Gambar',
  rect: 'Kotak',
  ellipse: 'Lingkaran',
  line: 'Garis',
  arrow: 'Panah',
  highlight: 'Stabilo',
  erase: 'Hapus isi',
  ink: 'Coretan',
};

const HINTS: Partial<Record<EditTool, string>> = {
  select: 'Pilih alat di atas halaman, atau klik isi yang sudah ditambahkan untuk mengubahnya.',
  text: 'Klik tulisan di halaman untuk mengubahnya, atau klik tempat kosong untuk menulis yang baru.',
  erase: 'Tarik di atas isi yang mau dihapus.',
};

interface Props {
  tool: EditTool;
  /** The mark's own values where one is selected, or else what the next will have. */
  pen: Pen;
  selected: Mark | null;
  /** Letters the font has no shape for. */
  missing: string[];
  /** Letters the document's own font lacks, so that the line is set in another. */
  lacking: string[];
  /** Whether the selected line runs off the page. */
  overflowing: boolean;
  /** What there is to say of the text on this page, while the text tool is on. */
  pageNote?: string;
  /** Whether the selected picture has had its background cleared. */
  cleared: boolean;
  manyPages: boolean;
  onPen: (change: Partial<Pen>, tag: string) => void;
  onClear: (clear: boolean) => void;
  onDuplicate: () => void;
  onEveryPage: () => void;
  onRemove: () => void;
  onHold: (hold: Hold) => void;
  onEmpty: () => void;
}

export function MarkOptions({ tool, pen, selected, missing, lacking, overflowing, pageNote, cleared, manyPages, onPen, onClear, onDuplicate, onEveryPage, onRemove, onHold, onEmpty }: Props) {
  const kind = selected?.kind ?? tool;
  const hint = selected ? undefined : (HINTS[kind as EditTool] ?? 'Tarik di halaman.');

  return (
    <div>
      <h2 className="text-[17px] font-medium tracking-[-0.01em]">{TITLES[kind]}</h2>
      {hint && <p className="mt-2 text-[14px] leading-snug text-slate">{hint}</p>}
      {hint && pageNote && <p role="status" className="mt-3 text-[14px] leading-snug text-slate">{pageNote}</p>}

      <div className="mt-5 flex flex-col gap-5 empty:hidden">
        {kind === 'text' && (
          <>
            <div className="flex gap-2">
              <label className="min-w-0 flex-1 text-[14px] font-medium">
                Huruf
                <select value={pen.font} onChange={(event) => onPen({ font: event.target.value as FontName }, 'font')} className="mt-2 h-11 w-full rounded-micro border border-ink/50 bg-white px-3 text-[15px] font-normal">
                  {FONTS.map((font) => (
                    <option key={font.value} value={font.value}>
                      {font.label}
                    </option>
                  ))}
                </select>
              </label>
              <SizeField label="Ukuran" value={pen.size} least={SIZE_RANGE.least} most={SIZE_RANGE.most} onValue={(size) => onPen({ size }, 'size')} />
            </div>
            <div className="flex flex-wrap gap-1.5">
              <Toggle label="Tebal" icon={Bold} on={pen.bold} onClick={() => onPen({ bold: !pen.bold }, 'bold')} />
              <Toggle label="Miring" icon={Italic} on={pen.italic} onClick={() => onPen({ italic: !pen.italic }, 'italic')} />
              <span aria-hidden className="mx-1 w-px self-stretch bg-dust" />
              {ALIGNS.map(({ value, label, icon }) => (
                <Toggle key={value} label={label} icon={icon} on={pen.align === value} onClick={() => onPen({ align: value }, 'align')} />
              ))}
            </div>
            <Colors label="Warna" options={INKS} value={pen.color} onValue={(color) => onPen({ color: color! }, 'color')} />
          </>
        )}

        {selected?.kind === 'retype' && (
          <>
            <div role="group" aria-label="Perataan" className="flex flex-wrap gap-1.5">
              {HOLDS.map(({ value, label, icon }) => (
                <Toggle key={value} label={label} icon={icon} on={selected.hold === value} onClick={() => onHold(value)} />
              ))}
            </div>
            {lacking.length > 0 && (
              <Warning>
                Huruf {lacking.slice(0, 8).join(' ')} tidak ada di dokumen ini, jadi baris ini memakai huruf yang mirip.
              </Warning>
            )}
            {overflowing && <Warning>Baris ini keluar dari tepi halaman.</Warning>}
          </>
        )}

        {(kind === 'text' || kind === 'retype') && missing.length > 0 && <Warning>Tanda {missing.slice(0, 8).join(' ')} tidak ada di huruf ini dan tidak akan ikut tersimpan.</Warning>}

        {kind === 'highlight' && <Colors label="Warna" options={MARKERS} value={pen.marker} onValue={(marker) => onPen({ marker: marker! }, 'marker')} />}

        {kind === 'erase' && (
          <>
            <Colors label="Warna penutup" options={INKS} value={pen.cover} onValue={(cover) => onPen({ cover: cover! }, 'cover')} />
            <p className="rounded-micro bg-signal/[0.08] px-4 py-3 text-[14px] leading-snug text-clay">
              Isi di bawahnya hilang dari berkas hasil dan tidak bisa dikembalikan. Isi yang sama di tempat lain tidak ikut terhapus.
            </p>
          </>
        )}

        {(kind === 'rect' || kind === 'ellipse' || kind === 'line' || kind === 'arrow' || kind === 'ink') && (
          <>
            <Colors label={kind === 'rect' || kind === 'ellipse' ? 'Warna garis' : 'Warna'} options={INKS} value={pen.stroke} onValue={(stroke) => onPen({ stroke: stroke! }, 'stroke')} />
            <label className="text-[14px] font-medium">
              <span className="flex justify-between">
                Tebal garis <span className="font-normal text-slate tabular-nums">{pen.width.toLocaleString('id-ID')} pt</span>
              </span>
              <input type="range" min={0.5} max={12} step={0.5} value={pen.width} onChange={(event) => onPen({ width: Number(event.target.value) }, 'width')} className="mt-3 w-full accent-[var(--color-ink)]" />
            </label>
          </>
        )}

        {(kind === 'rect' || kind === 'ellipse') && (
          <>
            <Colors label="Isi" options={INKS} value={pen.fill} none="Tanpa isi" onValue={(fill) => onPen({ fill }, 'fill')} />
            {pen.fill && (
              <p className="rounded-micro bg-signal/[0.08] px-4 py-3 text-[14px] leading-snug text-clay">
                Yang tertutup hanya tidak terlihat. Tulisan di bawahnya masih ada di berkas dan bisa disalin. Untuk membuangnya, pakai Hapus isi.
              </p>
            )}
          </>
        )}

        {selected?.kind === 'image' && (
          <label className="flex cursor-pointer items-start gap-3 text-[14px] leading-snug">
            <input type="checkbox" checked={cleared} onChange={(event) => onClear(event.target.checked)} className="mt-0.5 size-4 shrink-0 accent-[var(--color-ink)]" />
            Hilangkan latar putih, untuk foto tanda tangan atau cap
          </label>
        )}

        {selected?.kind === 'retype' && (
          <div className="flex flex-col items-start gap-1 border-t border-dust/70 pt-4">
            <Action icon={RotateCcw} label="Kembalikan ke aslinya" onClick={onRemove} />
            {selected.text !== '' && <Action icon={Trash2} label="Hapus baris" onClick={onEmpty} />}
          </div>
        )}

        {selected && selected.kind !== 'retype' && (
          <div className="flex flex-col items-start gap-1 border-t border-dust/70 pt-4">
            <Action icon={Copy} label="Gandakan" onClick={onDuplicate} />
            {manyPages && <Action icon={Files} label="Salin ke semua halaman" onClick={onEveryPage} />}
            <Action icon={Trash2} label="Hapus" onClick={onRemove} />
          </div>
        )}
      </div>
    </div>
  );
}

function Warning({ children }: { children: React.ReactNode }) {
  return (
    <p role="status" className="rounded-micro bg-signal/[0.08] px-4 py-3 text-[14px] leading-snug text-clay">
      {children}
    </p>
  );
}

function Action({ icon: Icon, label, onClick }: { icon: LucideIcon; label: string; onClick: () => void }) {
  return (
    <button type="button" onClick={onClick} className="-mx-2 inline-flex min-h-11 items-center gap-2.5 rounded-micro px-2 text-[15px] text-granite transition-colors hover:text-ink">
      <Icon aria-hidden className="size-4" />
      {label}
    </button>
  );
}

function Toggle({ label, icon: Icon, on, onClick }: { label: string; icon: LucideIcon; on: boolean; onClick: () => void }) {
  return (
    <button
      type="button"
      aria-label={label}
      title={label}
      aria-pressed={on}
      onClick={onClick}
      className={cn('grid size-11 place-items-center rounded-micro transition-colors', on ? 'bg-ink text-canvas' : 'bg-white text-ink hover:bg-canvas')}
    >
      <Icon aria-hidden className="size-4.5" />
    </button>
  );
}

/** Takes a number once it is a whole one: "1" on the way to "12" is not a size yet. */
function SizeField({ label, value, least, most, onValue }: { label: string; value: number; least: number; most: number; onValue: (value: number) => void }) {
  return (
    <label className="w-24 shrink-0 text-[14px] font-medium">
      {label}
      <input
        // Another value from outside replaces what was typed.
        key={value}
        type="number"
        min={least}
        max={most}
        step={1}
        defaultValue={value}
        onChange={(event) => {
          // The arrows of the field, and the wheel, change it at once.
          const typing = (event.nativeEvent as InputEvent).inputType?.startsWith('insert') || (event.nativeEvent as InputEvent).inputType?.startsWith('delete');
          if (!typing) settle(event.target, value, least, most, onValue);
        }}
        onBlur={(event) => settle(event.target, value, least, most, onValue)}
        onKeyDown={(event) => event.key === 'Enter' && settle(event.currentTarget, value, least, most, onValue)}
        className="mt-2 h-11 w-full rounded-micro border border-ink/50 bg-white px-3 text-[15px] font-normal tabular-nums"
      />
    </label>
  );
}

function settle(field: HTMLInputElement, old: number, least: number, most: number, onValue: (value: number) => void) {
  const value = Number(field.value);
  if (!field.value || !Number.isFinite(value)) field.value = String(old);
  else if (value !== old) onValue(Math.min(most, Math.max(least, value)));
}

function Colors({
  label,
  options,
  value,
  none,
  onValue,
}: {
  label: string;
  options: { value: string; label: string }[];
  value: string | null;
  /** Names the choice of no colour, where there is one. */
  none?: string;
  onValue: (value: string | null) => void;
}) {
  const own = value !== null && !options.some((option) => option.value === value);
  const swatch = (on: boolean) => cn('relative grid size-9 place-items-center rounded-full border transition-shadow', on ? 'border-white ring-2 ring-ink' : 'border-ink/25 hover:ring-2 hover:ring-dust');
  return (
    <fieldset>
      <legend className="text-[14px] font-medium">{label}</legend>
      <div className="mt-2.5 flex flex-wrap gap-2.5">
        {none && (
          <button type="button" aria-label={none} title={none} aria-pressed={value === null} onClick={() => onValue(null)} className={cn(swatch(value === null), 'overflow-hidden bg-white')}>
            <span aria-hidden className="h-px w-12 -rotate-45 bg-signal" />
          </button>
        )}
        {options.map((option) => (
          <button
            key={option.value}
            type="button"
            aria-label={option.label}
            title={option.label}
            aria-pressed={option.value === value}
            onClick={() => onValue(option.value)}
            className={swatch(option.value === value)}
            style={{ backgroundColor: option.value }}
          />
        ))}
        <span className={cn(swatch(own), 'overflow-hidden')} style={{ background: own ? value! : 'conic-gradient(#e53935, #fdd835, #43a047, #1e88e5, #8e24aa, #e53935)' }}>
          <input type="color" aria-label={`${label}: warna lain`} title="Warna lain" value={value ?? '#000000'} onChange={(event) => onValue(event.target.value)} className="absolute inset-0 size-full cursor-pointer opacity-0" />
        </span>
      </div>
    </fieldset>
  );
}
