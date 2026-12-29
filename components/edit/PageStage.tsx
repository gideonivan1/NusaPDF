'use client';

import { useEffect, useMemo, useRef, useState } from 'react';
import { nanoid } from 'nanoid';
import { familyOf, metricsOf } from '@/lib/edit/fonts';
import { isImage } from '@/lib/edit/images';
import { boxOf, fontFile, type Ink, layoutText, LINE_HEIGHT, toInk } from '@/lib/edit/ink';
import { type Box, type Handle, type InkMark, keepOnPage, type Mark, moveMark, type Point, resizeMark, type RetypeMark, textTag, type TextMark } from '@/lib/edit/marks';
import { compose } from '@/lib/edit/retype/compose';
import { spokenParts, type TextLine, textOf } from '@/lib/edit/retype/lines';
import { drawn, type EditTool, newText, ordinary, type Pen } from '@/lib/edit/pen';
import type { PageGeometry } from '@/lib/edit/geometry';
import { renderPage } from '@/lib/pdf/render';
import { cn } from '@/lib/utils';

interface Props {
  localId: string;
  /** 0-indexed. */
  page: number;
  geometry: PageGeometry;
  zoom: number;
  /** The marks on this page, lowest first. */
  marks: Mark[];
  /** Those the page has itself, and that can be changed. */
  lines: TextLine[];
  imageUrl: (image: string) => string | undefined;
  tool: EditTool;
  pen: Pen;
  selected: string | null;
  editing: string | null;
  onSelect: (id: string | null) => void;
  onEdit: (id: string | null) => void;
  onAdd: (mark: Mark, tag?: string) => void;
  onUpdate: (id: string, change: (mark: Mark) => Mark, tag?: string) => void;
  onRemove: (id: string) => void;
  /** Leaves a text; one without letters goes. */
  onLeaveText: (id: string) => void;
  onDropImages: (files: File[], at: Point) => void;
  onRetype: (line: TextLine) => void;
}

/** The page as a picture, without the lines that are drawn over it. */
interface Picture {
  key: string;
  without: string;
  url: string;
}

interface Drag {
  /** Names it for the undo history. */
  tag: string;
  mark: Mark;
  box: Box;
  handle: Handle | null;
  from: Point;
  moved: boolean;
  /** It was selected already, so a click without a move means to edit it. */
  again: boolean;
}

/** How far, in pixels of the screen, a press may stray and still be a click. */
const STRAY = 4;

export function PageStage(props: Props) {
  const { localId, page, geometry, zoom, marks, lines, imageUrl, tool, pen, selected, editing } = props;
  const { width, height } = geometry;

  const frame = useRef<HTMLDivElement>(null);
  const svg = useRef<SVGSVGElement>(null);
  const [room, setRoom] = useState(0);
  const [pictures, setPictures] = useState<Picture[]>([]);
  // A press that ends the typing does nothing else.
  const wasTyping = useRef(false);

  const drag = useRef<Drag | null>(null);
  const [draft, setDraft] = useState<{ from: Point; mark: Mark } | null>(null);

  /* ----------------------------------------------------------- the page */

  useEffect(() => {
    const element = frame.current;
    if (!element) return;
    const observer = new ResizeObserver(([entry]) => setRoom(Math.floor(entry.contentRect.width)));
    observer.observe(element);
    return () => observer.disconnect();
  }, []);

  // A finger on a mark moves it; elsewhere it scrolls the page. Browsers do not
  // heed `touch-action` on parts of a drawing, and React listens passively.
  useEffect(() => {
    const element = svg.current;
    if (!element) return;
    const hold = (event: TouchEvent) => {
      if (event.touches.length === 1 && (event.target as Element).closest('[data-mark][tabindex="0"], [data-handle]')) event.preventDefault();
    };
    element.addEventListener('touchstart', hold, { passive: false });
    return () => element.removeEventListener('touchstart', hold);
  }, []);

  // A portrait page fills the column; a landscape or small one is not blown up past it.
  const wide = Math.round(room * zoom);
  const scale = wide / width;
  const key = `${localId}/${page}`;
  // The lines that were changed are drawn like marks, and are no longer in the picture.
  const changed = marks.filter((mark): mark is RetypeMark => mark.kind === 'retype');
  const without = [...new Set(changed.flatMap(({ line }) => line.ops))].sort((a, b) => a - b).join(' ');
  const leads = [...new Set(changed.flatMap(({ line }) => (line.leads ? line.ops : [])))].sort((a, b) => a - b).join(' ');
  const picture = pictures.find((one) => one.key === key && one.without === without) ?? pictures.findLast((one) => one.key === key);

  useEffect(() => {
    if (wide === 0) return;
    const abort = new AbortController();
    // Waits out a window being resized.
    const timer = window.setTimeout(() => {
      const numbers = (list: string) => new Set(list ? list.split(' ').map(Number) : []);
      renderPage(localId, page + 1, { width: wide, signal: abort.signal, without: { ops: numbers(without), leads: numbers(leads) } })
        .then((blob) => {
          if (abort.signal.aborted) return;
          const url = URL.createObjectURL(blob);
          setPictures((old) => {
            const made = { key: `${localId}/${page}`, without, url };
            // The whole page stays at hand, for when a line is left as it was.
            const kept = old.filter((one) => one.key === made.key && one.without === '' && without !== '');
            for (const one of old) if (!kept.includes(one)) URL.revokeObjectURL(one.url);
            return [...kept, made];
          });
        })
        .catch(() => {
          // The page stays blank, and can still be added to.
        });
    }, 60);
    return () => {
      window.clearTimeout(timer);
      abort.abort();
    };
  }, [localId, page, wide, without, leads]);

  /* -------------------------------------------------------- the pointer */

  const pointAt = (event: { clientX: number; clientY: number }): Point => {
    const box = svg.current!.getBoundingClientRect();
    return { x: ((event.clientX - box.left) / box.width) * width, y: ((event.clientY - box.top) / box.height) * height };
  };

  const take = (event: React.PointerEvent, mark: Mark, handle: Handle | null) => {
    if (event.button !== 0) return;
    event.stopPropagation();
    svg.current?.setPointerCapture(event.pointerId);
    drag.current = { tag: `geser:${nanoid(6)}`, mark, box: boxOf(mark, metricsOf), handle, from: pointAt(event), moved: false, again: selected === mark.id };
    props.onSelect(mark.id);
  };

  const onPointerDown = (event: React.PointerEvent) => {
    if (event.button !== 0) return;
    wasTyping.current = editing !== null;
    const from = pointAt(event);
    if (tool === 'select') {
      props.onSelect(null);
      return;
    }
    if (tool === 'text') {
      if (editing || selected) props.onSelect(null);
      return;
    }
    svg.current?.setPointerCapture(event.pointerId);
    props.onSelect(null);
    const id = nanoid(8);
    if (tool === 'ink') setDraft({ from, mark: { kind: 'ink', id, page, points: [from], stroke: pen.stroke, width: pen.width } });
    else setDraft({ from, mark: drawn(tool, id, page, from, from, pen) });
  };

  const onPointerMove = (event: React.PointerEvent) => {
    const at = pointAt(event);
    if (draft) {
      if (draft.mark.kind === 'ink') {
        // A quick hand moves far between two frames: take every point in between.
        const passed = (event.nativeEvent.getCoalescedEvents?.() ?? []).map(pointAt);
        const points = [...draft.mark.points];
        for (const point of passed.length > 0 ? passed : [at]) {
          const last = points[points.length - 1];
          if (Math.hypot(point.x - last.x, point.y - last.y) >= 0.7) points.push(point);
        }
        setDraft({ ...draft, mark: { ...draft.mark, points } });
      } else if (tool !== 'select' && tool !== 'text' && tool !== 'ink') {
        setDraft({ ...draft, mark: drawn(tool, draft.mark.id, page, draft.from, at, pen, event.shiftKey) });
      }
      return;
    }

    const current = drag.current;
    if (!current) return;
    const [dx, dy] = [at.x - current.from.x, at.y - current.from.y];
    if (!current.moved && Math.hypot(dx, dy) * scale < STRAY) return;
    current.moved = true;
    const { mark, box, handle } = current;
    const square = event.shiftKey;
    props.onUpdate(
      mark.id,
      () => (handle ? resizeMark(mark, box, handle, dx, dy, square) : keepOnPage(moveMark(mark, dx, dy), { ...box, x: box.x + dx, y: box.y + dy }, geometry)),
      current.tag,
    );
  };

  const onPointerUp = (event: React.PointerEvent) => {
    if (draft) {
      const { from, mark } = draft;
      setDraft(null);
      const to = pointAt(event);
      const clicked = Math.hypot(to.x - from.x, to.y - from.y) * scale < STRAY;
      if (mark.kind === 'ink' || !clicked) props.onAdd(mark);
      else if (tool !== 'select' && tool !== 'text' && tool !== 'ink') props.onAdd(ordinary(tool, mark.id, page, from, pen));
      return;
    }
    const current = drag.current;
    drag.current = null;
    if (current) {
      if (!current.moved && !current.handle && isWords(current.mark) && (current.again || tool === 'text')) props.onEdit(current.mark.id);
      return;
    }
    if (tool === 'text' && event.button === 0 && !editing && !wasTyping.current) addText(pointAt(event));
  };

  const addText = (at: Point) => {
    const mark = newText(nanoid(8), page, at, pen);
    props.onAdd(mark, textTag(mark.id));
    props.onEdit(mark.id);
  };

  /* ------------------------------------------------------- the keyboard */

  const onKeyDown = (event: React.KeyboardEvent) => {
    if (event.ctrlKey || event.metaKey || event.altKey) return;
    if (event.key === 'Escape') {
      props.onSelect(null);
      return;
    }
    const mark = marks.find((one) => one.id === selected);
    if (!mark) {
      // For those who cannot point: Enter on the page adds one in its middle.
      if (event.key !== 'Enter' || event.target !== svg.current) return;
      const middle = { x: width / 2, y: height / 2 };
      event.preventDefault();
      if (tool === 'text') addText(middle);
      else if (tool !== 'select' && tool !== 'ink') props.onAdd(ordinary(tool, nanoid(8), page, middle, pen));
      return;
    }
    const step = event.shiftKey ? 10 : 1;
    const moves: Record<string, [number, number]> = { ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] };
    if (moves[event.key]) {
      event.preventDefault();
      const [dx, dy] = moves[event.key];
      props.onUpdate(
        mark.id,
        (one) => {
          const box = boxOf(one, metricsOf);
          return keepOnPage(moveMark(one, dx, dy), { ...box, x: box.x + dx, y: box.y + dy }, geometry);
        },
        `panah:${mark.id}`,
      );
    } else if (event.key === 'Delete' || event.key === 'Backspace') {
      event.preventDefault();
      props.onRemove(mark.id);
      svg.current?.focus();
    } else if (event.key === 'Enter' && isWords(mark)) {
      event.preventDefault();
      props.onEdit(mark.id);
    }
  };

  const chosen = marks.find((mark) => mark.id === selected) ?? null;
  const typed = marks.filter(isWords).find((mark) => mark.id === editing) ?? null;
  const parts = useMemo(() => lines.map((line) => ({ line, spoken: spokenParts(line) })), [lines]);

  return (
    <div ref={frame} className="overflow-x-auto rounded-micro">
      <div className="relative mx-auto bg-white shadow-card" style={{ width: wide || '100%', aspectRatio: `${width} / ${height}` }}>
        <svg
          ref={svg}
          viewBox={`0 0 ${width} ${height}`}
          className={cn('absolute inset-0 size-full select-none', tool === 'text' ? 'cursor-text' : tool !== 'select' && 'cursor-crosshair')}
          // A finger scrolls the page, unless it is drawing on it.
          style={{ touchAction: tool === 'select' || tool === 'text' ? 'auto' : 'none' }}
          role="group"
          tabIndex={0}
          aria-label={`Halaman ${page + 1}`}
          onPointerDown={onPointerDown}
          onPointerMove={onPointerMove}
          onPointerUp={onPointerUp}
          onPointerCancel={() => {
            drag.current = null;
            setDraft(null);
          }}
          onKeyDown={onKeyDown}
          onDragOver={(event) => event.preventDefault()}
          onDrop={(event) => {
            event.preventDefault();
            const files = Array.from(event.dataTransfer.files).filter(isImage);
            if (files.length > 0) props.onDropImages(files, pointAt(event));
          }}
        >
          {/* Within the drawing, so that highlighting mixes with it as it will on paper. */}
          {picture && <image href={picture.url} width={width} height={height} preserveAspectRatio="none" />}

          {tool === 'text' &&
            parts.map(({ line, spoken }) => (
              <g
                key={line.id}
                data-line={line.id}
                role="button"
                tabIndex={0}
                aria-label={`Ubah: ${textOf(line).slice(0, 60)}`}
                transform={`matrix(${line.along[0]} ${line.along[1]} ${-line.along[1]} ${line.along[0]} ${line.start[0]} ${line.start[1]})`}
                className="group cursor-text outline-none"
                onPointerDown={(event) => event.stopPropagation()}
                onPointerUp={(event) => event.stopPropagation()}
                onClick={() => props.onRetype(line)}
                onKeyDown={(event) => {
                  if (event.key !== 'Enter') return;
                  event.preventDefault();
                  event.stopPropagation();
                  props.onRetype(line);
                }}
              >
                {spoken.map(([from, to]) => (
                  <rect
                    key={from}
                    x={from - 1.5}
                    y={-line.size * 0.85}
                    width={to - from + 3}
                    height={line.size * 1.15}
                    rx={1.5}
                    strokeWidth={1 / scale}
                    className="fill-signal-light/0 stroke-signal-light/35 transition-colors group-hover:fill-signal-light/15 group-hover:stroke-signal-light group-focus-visible:fill-signal-light/15 group-focus-visible:stroke-signal"
                  />
                ))}
              </g>
            ))}

          {marks.map((mark) => {
            const open = tool === 'select' || (tool === 'text' && isWords(mark));
            return (
              <g
                key={mark.id}
                data-mark={mark.id}
                role="button"
                tabIndex={open ? 0 : -1}
                aria-label={nameOf(mark)}
                aria-pressed={mark.id === selected}
                onFocus={(event) => event.target.matches(':focus-visible') && props.onSelect(mark.id)}
                onPointerDown={open ? (event) => take(event, mark, null) : undefined}
                // What is focused is selected, and shows it by its handles.
                className={cn('outline-none', open ? 'cursor-move' : 'pointer-events-none')}
                // While it is being placed, one has to see what it lies on.
                opacity={mark.kind === 'erase' && mark.id === selected ? 0.55 : undefined}
              >
                {mark.id !== editing && <Drawing ink={toInk(mark, metricsOf)} imageUrl={imageUrl} />}
                <Grip mark={mark} slack={12 / scale} />
              </g>
            );
          })}

          {draft && (
            <g opacity={draft.mark.kind === 'erase' ? 0.55 : undefined}>
              <Drawing ink={toInk(draft.mark, metricsOf)} imageUrl={imageUrl} />
            </g>
          )}
          {chosen && !typed && tool !== 'ink' && <Selection mark={chosen} scale={scale} onTake={take} />}
        </svg>

        {typed && scale > 0 && (
          <Field
            key={typed.id}
            text={typed.text}
            oneLine={typed.kind === 'retype'}
            style={typed.kind === 'retype' ? placeOfLine(typed, scale) : placeOfText(typed, scale)}
            onText={(text) => props.onUpdate(typed.id, (mark) => ({ ...(mark as TextMark | RetypeMark), text }), textTag(typed.id))}
            onLeave={() => props.onLeaveText(typed.id)}
          />
        )}
      </div>
    </div>
  );
}

/** Exactly what the PDF will hold. */
function Drawing({ ink, imageUrl }: { ink: Ink[]; imageUrl: (image: string) => string | undefined }) {
  return ink.map((item, index) => {
    if (item.op === 'image') return <image key={index} href={imageUrl(item.image)} x={item.x} y={item.y} width={item.w} height={item.h} preserveAspectRatio="none" />;
    if (item.op === 'path') {
      return (
        <path
          key={index}
          d={item.d}
          fill={item.fill ?? 'none'}
          stroke={item.stroke}
          strokeWidth={item.width}
          strokeLinecap={item.round ? 'round' : 'butt'}
          strokeLinejoin={item.round ? 'round' : 'miter'}
          style={item.multiply ? { mixBlendMode: 'multiply' } : undefined}
        />
      );
    }
    if (item.op === 'letters') {
      return (
        <text
          key={index}
          transform={`matrix(${item.matrix.join(' ')})`}
          fill={item.color ?? 'none'}
          stroke={item.stroke ?? undefined}
          strokeWidth={item.stroke ? item.width : undefined}
          opacity={item.alpha}
          fontSize={item.size}
          style={{
            // Exactly as pdf.js sets it, or in one of ours.
            fontFamily: item.file ? familyOf(item.file) : item.family,
            fontWeight: item.file ? 400 : item.weight,
            fontStyle: item.file ? 'normal' : item.slant,
            whiteSpace: 'pre', fontKerning: 'none', fontVariantLigatures: 'none', letterSpacing: 0, textRendering: 'geometricPrecision',
          }}
        >
          {item.letters.map(({ char, x }, at) => (
            <tspan key={at} x={x} y={0}>
              {char}
            </tspan>
          ))}
        </text>
      );
    }
    return item.lines.map((line, at) => (
      <text
        key={`${index}/${at}`}
        x={line.x}
        y={line.y}
        fill={item.color}
        fontSize={item.size}
        fontFamily={familyOf(item.font)}
        style={{ whiteSpace: 'pre', fontWeight: 400, fontKerning: 'none', fontVariantLigatures: 'none', letterSpacing: 0, textRendering: 'geometricPrecision' }}
      >
        {line.text}
      </text>
    ));
  });
}

/** Where a mark can be taken hold of: wider than a thin line, and not inside an empty frame. */
function Grip({ mark, slack }: { mark: Mark; slack: number }) {
  const box = boxOf(mark, metricsOf);
  const outline = mark.kind === 'line' || mark.kind === 'arrow' || mark.kind === 'ink' || ((mark.kind === 'rect' || mark.kind === 'ellipse') && !mark.fill);
  if (!outline) return <rect x={box.x} y={box.y} width={box.w} height={box.h} fill="transparent" />;
  const [first] = toInk(mark, metricsOf);
  if (first?.op !== 'path') return null;
  return <path d={first.d} fill="none" stroke="transparent" strokeWidth={Math.max((mark as InkMark).width, slack)} pointerEvents="stroke" />;
}

function Selection({ mark, scale, onTake }: { mark: Mark; scale: number; onTake: (event: React.PointerEvent, mark: Mark, handle: Handle) => void }) {
  const box = boxOf(mark, metricsOf);
  const gap = (mark.kind === 'retype' ? 1 : 3) / scale;
  const [left, top, right, bottom] = [box.x, box.y, box.x + box.w, box.y + box.h];
  const handles: [Handle, number, number, string][] =
    mark.kind === 'retype'
      ? []
      : mark.kind === 'text'
      ? [['e', right + gap, (top + bottom) / 2, 'cursor-ew-resize']]
      : mark.kind === 'line' || mark.kind === 'arrow'
        ? [
            ['from', mark.from.x, mark.from.y, 'cursor-move'],
            ['to', mark.to.x, mark.to.y, 'cursor-move'],
          ]
        : [
            ['nw', left, top, 'cursor-nwse-resize'],
            ['ne', right, top, 'cursor-nesw-resize'],
            ['sw', left, bottom, 'cursor-nesw-resize'],
            ['se', right, bottom, 'cursor-nwse-resize'],
          ];
  return (
    <g>
      {mark.kind !== 'line' && mark.kind !== 'arrow' && (
        <rect
          x={left - gap}
          y={top - gap}
          width={box.w + 2 * gap}
          height={box.h + 2 * gap}
          fill="none"
          stroke="var(--color-signal-light)"
          strokeWidth={1.5 / scale}
          strokeDasharray={`${5 / scale} ${4 / scale}`}
          pointerEvents="none"
        />
      )}
      {handles.map(([handle, x, y, cursor]) => (
        <g key={handle} data-handle={handle} className={cursor} onPointerDown={(event) => onTake(event, mark, handle)}>
          <circle cx={x} cy={y} r={14 / scale} fill="transparent" />
          <circle cx={x} cy={y} r={5.5 / scale} fill="#ffffff" stroke="var(--color-ink)" strokeWidth={1.5 / scale} />
        </g>
      ))}
    </g>
  );
}

const isWords = (mark: Mark): mark is TextMark | RetypeMark => mark.kind === 'text' || mark.kind === 'retype';

const PLAIN: React.CSSProperties = { fontWeight: 400, fontKerning: 'none', fontVariantLigatures: 'none' };

function placeOfText(mark: TextMark, scale: number): React.CSSProperties {
  const layout = layoutText(mark, metricsOf(fontFile(mark)));
  return {
    ...PLAIN,
    left: mark.x * scale,
    top: mark.y * scale,
    // Room for the next letter, which is drawn before the width follows it.
    width: layout.w * scale + (mark.w === null && mark.align === 'left' ? mark.size * scale : 2),
    height: layout.h * scale,
    fontFamily: familyOf(fontFile(mark)),
    fontSize: mark.size * scale,
    lineHeight: LINE_HEIGHT,
    letterSpacing: 0,
    whiteSpace: mark.w === null ? 'pre' : 'pre-wrap',
    textAlign: mark.align,
    color: mark.color,
  };
}

/** In one of our fonts while it is typed, spread to be as wide as it will be. */
function placeOfLine(mark: RetypeMark, scale: number): React.CSSProperties {
  const { line, text, hold } = mark;
  const { from, width } = compose(line, text, hold, metricsOf);
  const style = line.styles[line.units[0].style];
  const { file } = line.fonts[style.font];
  const metrics = metricsOf(file);
  const size = Math.hypot(style.shape[2], style.shape[3]);
  const count = [...text].length;
  const spread = count > 1 ? (width - metrics.width(text) * size) / count : 0;
  const high = LINE_HEIGHT * size;
  const base = (high - (metrics.ascent + metrics.descent) * size) / 2 + metrics.ascent * size;
  return {
    ...PLAIN,
    left: (line.start[0] + mark.x) * scale,
    top: (line.start[1] + mark.y) * scale,
    width: (Math.max(width, size) + size) * scale,
    height: high * scale,
    transformOrigin: '0 0',
    transform: `rotate(${Math.atan2(line.along[1], line.along[0])}rad) translate(${from * scale}px, ${-base * scale}px)`,
    fontFamily: familyOf(file),
    fontSize: size * scale,
    lineHeight: LINE_HEIGHT,
    letterSpacing: Math.max(-0.12 * size, Math.min(0.5 * size, spread)) * scale,
    whiteSpace: 'pre',
    color: style.color,
  };
}

/** Typing happens in a field of the browser's own, laid over where the text is. */
function Field({ text, oneLine, style, onText, onLeave }: { text: string; oneLine: boolean; style: React.CSSProperties; onText: (text: string) => void; onLeave: () => void }) {
  const field = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    const element = field.current;
    if (!element) return;
    element.focus({ preventScroll: true });
    element.setSelectionRange(element.value.length, element.value.length);
  }, []);

  return (
    <textarea
      ref={field}
      value={text}
      onChange={(event) => onText(oneLine ? event.target.value.replace(/\s*\n\s*/g, ' ') : event.target.value)}
      onBlur={onLeave}
      onKeyDown={(event) => {
        if (event.key === 'Escape' || (oneLine && event.key === 'Enter' && !event.nativeEvent.isComposing)) {
          event.preventDefault();
          field.current?.blur();
        }
      }}
      aria-label="Isi teks"
      spellCheck={false}
      rows={1}
      // Lines of the page stand close together, and the next ones have to stay readable.
      className={cn('absolute m-0 resize-none overflow-hidden border-0 bg-transparent p-0 outline-2 outline-signal-light outline-dashed', oneLine ? 'outline-offset-0' : 'outline-offset-4')}
      style={style}
    />
  );
}

export function nameOf(mark: Mark): string {
  switch (mark.kind) {
    case 'text':
      return `Teks: ${mark.text.trim().slice(0, 40) || 'kosong'}`;
    case 'retype':
      return `Teks asli: ${mark.text.trim().slice(0, 40) || 'dihapus'}`;
    case 'image':
      return 'Gambar';
    case 'rect':
      return 'Kotak';
    case 'ellipse':
      return 'Lingkaran';
    case 'line':
      return 'Garis';
    case 'arrow':
      return 'Panah';
    case 'highlight':
      return 'Stabilo';
    case 'erase':
      return 'Hapus isi';
    case 'ink':
      return 'Coretan';
  }
}
