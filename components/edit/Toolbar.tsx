'use client';

import { useRef } from 'react';
import { ArrowUpRight, Circle, Eraser, Highlighter, ImagePlus, type LucideIcon, MousePointer2, PencilLine, Redo2, Slash, Square, Type, Undo2 } from 'lucide-react';
import type { EditTool } from '@/lib/edit/pen';
import { cn } from '@/lib/utils';

const TOOLS: { value: EditTool; label: string; icon: LucideIcon }[] = [
  { value: 'select', label: 'Pilih', icon: MousePointer2 },
  { value: 'text', label: 'Teks', icon: Type },
  { value: 'ink', label: 'Coretan', icon: PencilLine },
  { value: 'highlight', label: 'Stabilo', icon: Highlighter },
  { value: 'rect', label: 'Kotak', icon: Square },
  { value: 'ellipse', label: 'Lingkaran', icon: Circle },
  { value: 'line', label: 'Garis', icon: Slash },
  { value: 'arrow', label: 'Panah', icon: ArrowUpRight },
  { value: 'erase', label: 'Hapus isi', icon: Eraser },
];

const BUTTON =
  'flex h-13 min-w-0 flex-1 flex-col items-center justify-center gap-1 rounded-micro text-[11px] sm:h-14 sm:min-w-[60px] sm:px-1.5 sm:text-[12px] leading-none font-medium transition-colors disabled:cursor-not-allowed disabled:text-dust';

export function Toolbar({
  tool,
  onTool,
  onImages,
  undo,
  redo,
}: {
  tool: EditTool;
  onTool: (tool: EditTool) => void;
  onImages: (files: File[]) => void;
  /** Absent when there is nothing to undo. */
  undo?: () => void;
  redo?: () => void;
}) {
  const picker = useRef<HTMLInputElement>(null);

  return (
    <div role="toolbar" aria-label="Alat edit" className="grid grid-cols-6 gap-0.5 rounded-btn bg-lifted p-1.5 shadow-nav ring-1 ring-dust/60 sm:flex sm:flex-wrap sm:gap-1 sm:p-2">
      {TOOLS.map(({ value, label, icon: Icon }) => (
        <button
          key={value}
          type="button"
          aria-pressed={tool === value}
          onClick={() => onTool(value)}
          className={cn(BUTTON, tool === value ? 'bg-ink text-canvas' : 'text-ink hover:bg-white')}
        >
          <Icon aria-hidden className="size-5" strokeWidth={1.75} />
          {label}
        </button>
      ))}

      <button type="button" onClick={() => picker.current?.click()} className={cn(BUTTON, 'text-ink hover:bg-white')}>
        <ImagePlus aria-hidden className="size-5" strokeWidth={1.75} />
        Gambar
      </button>
      <input
        ref={picker}
        type="file"
        data-role="gambar"
        accept="image/jpeg,image/png,image/webp"
        multiple
        className="hidden"
        aria-hidden
        tabIndex={-1}
        onChange={(event) => {
          onImages(Array.from(event.target.files ?? []));
          // The same picture may be chosen again.
          event.target.value = '';
        }}
      />

      <button type="button" onClick={undo} disabled={!undo} title="Ctrl + Z" className={cn(BUTTON, 'text-ink hover:bg-white')}>
        <Undo2 aria-hidden className="size-5" strokeWidth={1.75} />
        Urungkan
      </button>
      <button type="button" onClick={redo} disabled={!redo} title="Ctrl + Shift + Z" className={cn(BUTTON, 'text-ink hover:bg-white')}>
        <Redo2 aria-hidden className="size-5" strokeWidth={1.75} />
        Ulangi
      </button>
    </div>
  );
}
