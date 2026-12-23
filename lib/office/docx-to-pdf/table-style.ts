/**
 * Formats a table style gives to parts of a table: its header row, its last
 * row, its outer columns, bands of rows and columns, and its corners. Which
 * cells those are follows Word, measured on its PDF export.
 */

import {
  mergeCell,
  mergePara,
  mergeRun,
  TABLE_PARTS,
  type CellFormat,
  type ParaProps,
  type RunProps,
  type TableBorders,
  type TableLook,
  type TablePartName,
  type TableStyle,
} from './styles';

/** Where a cell stands: counted in cells along its row, whatever they span. */
export interface CellPlace {
  row: number;
  rows: number;
  cell: number;
  cells: number;
  /** Rows at the top that repeat on every page; the style's first row is all of them. */
  headers: number;
}

/** The outer sides of a part that a cell lies on. */
type Rim = Record<'top' | 'bottom' | 'left' | 'right', boolean>;

/** The rims of the cell in the parts it belongs to. */
function partsOf(place: CellPlace, look: TableLook, style: TableStyle): Map<TablePartName, Rim> {
  const { row, rows, cell, cells, headers } = place;
  const out = new Map<TablePartName, Rim>();
  const whole: Rim = { top: row === 0, bottom: row === rows - 1, left: cell === 0, right: cell === cells - 1 };

  const firstRow = look.firstRow && row < headers;
  const lastRow = look.lastRow && row === rows - 1 && !firstRow;
  const firstCol = look.firstCol && cell === 0;
  const lastCol = look.lastCol && cell === cells - 1 && !firstCol;
  if (firstRow) out.set('firstRow', { ...whole, bottom: row === headers - 1 });
  if (lastRow) out.set('lastRow', { ...whole, top: true });
  if (firstCol) out.set('firstCol', { ...whole, right: true });
  if (lastCol) out.set('lastCol', { ...whole, left: true });

  // Measured: for the bands, a first or last row or column only counts apart
  // when the style has something to say about it.
  const apart = (on: boolean, name: TablePartName) => on && style.parts[name] !== undefined;
  const [headRow, footRow] = [apart(look.firstRow, 'firstRow'), apart(look.lastRow, 'lastRow')];
  const [headCol, footCol] = [apart(look.firstCol, 'firstCol'), apart(look.lastCol, 'lastCol')];
  const band = (at: number, size: number) => ({ odd: Math.floor(at / size) % 2 === 0, first: at % size === 0, last: at % size === size - 1 });
  if (look.rowBands && style.rowBand > 0 && !(firstRow && headRow) && !(lastRow && footRow)) {
    const { odd, first, last } = band(row - (headRow ? headers : 0), style.rowBand);
    out.set(odd ? 'band1Horz' : 'band2Horz', { ...whole, top: first, bottom: last || row === rows - (footRow ? 2 : 1) });
  }
  if (look.colBands && style.colBand > 0 && !(firstCol && headCol) && !(lastCol && footCol)) {
    const { odd, first, last } = band(cell - (headCol ? 1 : 0), style.colBand);
    out.set(odd ? 'band1Vert' : 'band2Vert', { ...whole, left: first, right: last || cell === cells - (footCol ? 2 : 1) });
  }

  const corner: Rim = { top: true, bottom: true, left: true, right: true };
  if (firstRow && firstCol) out.set('nwCell', corner);
  if (firstRow && lastCol) out.set('neCell', corner);
  if (lastRow && firstCol) out.set('swCell', corner);
  if (lastRow && lastCol) out.set('seCell', corner);
  return out;
}

/** A part's borders as this cell shows them: its outer ones on the rim, its inner ones elsewhere. */
function onCell(borders: TableBorders, rim: Rim): TableBorders {
  const sides = {
    top: rim.top ? borders.top : borders.insideH,
    bottom: rim.bottom ? borders.bottom : borders.insideH,
    left: rim.left ? borders.left : borders.insideV,
    right: rim.right ? borders.right : borders.insideV,
  };
  return Object.fromEntries(Object.entries(sides).filter(([, border]) => border !== undefined));
}

/** What the table's style makes of one cell, with all its parts put together. */
export function styleCell(style: TableStyle, look: TableLook, place: CellPlace): { cell: CellFormat; para: ParaProps; run: RunProps; height?: number } {
  const rims = partsOf(place, look, style);
  let { cell, para, run } = style;
  let height: number | undefined;
  for (const name of TABLE_PARTS) {
    const [rim, part] = [rims.get(name), style.parts[name]];
    if (!rim || !part) continue;
    cell = mergeCell(cell, part.cell && { ...part.cell, borders: part.cell.borders && onCell(part.cell.borders, rim) });
    para = mergePara(para, part.para);
    run = mergeRun(run, part.run);
    height = part.height ?? height;
  }
  // Measured: where a style sets all cells upright, its parts do not change that.
  return { cell: { ...cell, vAlign: style.cell.vAlign ?? cell.vAlign }, para, run, height };
}
