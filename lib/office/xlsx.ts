import {
  buildArchive,
  columnToIndex,
  escapeXml,
  findAll,
  indexToColumn,
  listEntries,
  openArchive,
  parseXml,
  readText,
  type Archive,
} from './ooxml';
import { decimalMarkOf, readNumber } from './numbers';

/** A sheet as a rectangular grid of already-formatted cell strings. */
export interface Sheet {
  name: string;
  rows: string[][];
}

/** A cell to be written. Text that is a number becomes one. */
export interface CellDraft {
  text: string;
  /** Yellow, for the reader to check. */
  marked?: boolean;
  /** Part of a ruled table: thin borders, and text that wraps. */
  bordered?: boolean;
}

export interface CellSpan {
  /** 0-indexed. */
  row: number;
  column: number;
  rowSpan: number;
  columnSpan: number;
}

export interface SheetDraft {
  name: string;
  rows: (string | CellDraft)[][];
  merges?: CellSpan[];
  /** Column widths in characters. */
  widths?: number[];
}

/* ==========================================================================
   Reading
   ========================================================================== */

export function readWorkbook(buffer: ArrayBuffer): Sheet[] {
  const archive = openArchive(buffer);

  const workbookXml = readText(archive, 'xl/workbook.xml');
  if (!workbookXml) throw new Error('Bukan berkas Excel (.xlsx) yang valid');

  const sharedStrings = readSharedStrings(archive);
  const relationships = readRelationships(archive);
  const workbook = parseXml(workbookXml);

  const sheets: Sheet[] = [];

  for (const [index, element] of findAll(workbook.documentElement, 'sheet').entries()) {
    const name = element.getAttribute('name') ?? `Sheet${index + 1}`;
    const relationId =
      element.getAttribute('r:id') ??
      element.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');

    // Fall back to positional matching when the relationship is missing —
    // some generators emit workbooks without usable r:id attributes.
    const target = relationId ? relationships[relationId] : undefined;
    const path = target
      ? normalisePath(target)
      : listEntries(archive, 'xl/worksheets/', '.xml')[index];

    const sheetXml = path ? readText(archive, path) : null;
    if (!sheetXml) continue;

    sheets.push({ name, rows: readSheetRows(sheetXml, sharedStrings) });
  }

  if (sheets.length === 0) throw new Error('Tidak ada lembar kerja yang dapat dibaca');
  return sheets;
}

function normalisePath(target: string): string {
  const cleaned = target.replace(/^\/+/, '');
  return cleaned.startsWith('xl/') ? cleaned : `xl/${cleaned}`;
}

function readRelationships(archive: Archive): Record<string, string> {
  const xml = readText(archive, 'xl/_rels/workbook.xml.rels');
  if (!xml) return {};

  const map: Record<string, string> = {};
  for (const element of findAll(parseXml(xml).documentElement, 'Relationship')) {
    const id = element.getAttribute('Id');
    const target = element.getAttribute('Target');
    if (id && target) map[id] = target;
  }
  return map;
}

function readSharedStrings(archive: Archive): string[] {
  const xml = readText(archive, 'xl/sharedStrings.xml');
  if (!xml) return [];

  // A shared string is either a single <t>, or several <r><t> runs that must
  // be concatenated — splitting a styled phrase across runs is common.
  return findAll(parseXml(xml).documentElement, 'si').map((si) =>
    findAll(si, 't')
      .map((t) => t.textContent ?? '')
      .join(''),
  );
}

function readSheetRows(xml: string, sharedStrings: string[]): string[][] {
  const sheet = parseXml(xml);
  const rows: string[][] = [];

  for (const rowElement of findAll(sheet.documentElement, 'row')) {
    // `r` is 1-indexed and may skip entirely empty rows.
    const rowIndex = Number(rowElement.getAttribute('r') ?? rows.length + 1) - 1;
    const cells: string[] = [];

    for (const cellElement of findAll(rowElement, 'c')) {
      const reference = cellElement.getAttribute('r');
      const columnIndex = reference ? columnToIndex(reference) : cells.length;
      cells[columnIndex] = readCellValue(cellElement, sharedStrings);
    }

    rows[rowIndex] = normaliseRow(cells);
  }

  // Sparse arrays would surface as holes downstream; fill them in.
  return trimTrailingEmpty(
    Array.from({ length: rows.length }, (_, index) => rows[index] ?? []),
  );
}

function readCellValue(cell: Element, sharedStrings: string[]): string {
  const type = cell.getAttribute('t');

  if (type === 'inlineStr') {
    return findAll(cell, 't')
      .map((t) => t.textContent ?? '')
      .join('');
  }

  const value = findAll(cell, 'v')[0]?.textContent ?? '';
  if (value === '') return '';

  switch (type) {
    case 's': {
      const index = Number(value);
      return sharedStrings[index] ?? '';
    }
    case 'b':
      return value === '1' ? 'TRUE' : 'FALSE';
    case 'e':
      return value; // formula error, e.g. #DIV/0!
    default:
      return value;
  }
}

function normaliseRow(cells: string[]): string[] {
  const filled = Array.from({ length: cells.length }, (_, index) => cells[index] ?? '');
  return trimTrailingEmptyCells(filled);
}

function trimTrailingEmptyCells(cells: string[]): string[] {
  let end = cells.length;
  while (end > 0 && cells[end - 1] === '') end--;
  return cells.slice(0, end);
}

function trimTrailingEmpty(rows: string[][]): string[][] {
  let end = rows.length;
  while (end > 0 && rows[end - 1].length === 0) end--;
  return rows.slice(0, end);
}

/* ==========================================================================
   Writing
   ========================================================================== */

/**
 * Emits a minimal but fully valid .xlsx.
 *
 * Values are written as `inlineStr`, which removes the need for a shared-string
 * table entirely. Cells holding a number are written as numbers, with a format
 * that shows them as they were printed (see numbers.ts).
 */
export function writeWorkbook(sheets: SheetDraft[]): Blob {
  const safeSheets = sheets.length > 0 ? sheets : [{ name: 'Sheet1', rows: [] }];
  const styles = new Styles();

  const files: Record<string, string> = {
    '[Content_Types].xml': contentTypes(safeSheets.length),
    '_rels/.rels': rootRels(),
    'xl/workbook.xml': workbookXml(safeSheets),
    'xl/_rels/workbook.xml.rels': workbookRels(safeSheets.length),
  };

  safeSheets.forEach((sheet, index) => {
    files[`xl/worksheets/sheet${index + 1}.xml`] = sheetXml(sheet, styles);
  });
  files['xl/styles.xml'] = styles.toXml();

  return buildArchive(files);
}

function contentTypes(sheetCount: number): string {
  const sheets = Array.from(
    { length: sheetCount },
    (_, index) =>
      `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
  ).join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets}</Types>`;
}

function rootRels(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`;
}

function workbookRels(sheetCount: number): string {
  const relations = Array.from(
    { length: sheetCount },
    (_, index) =>
      `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`,
  ).join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relations}<Relationship Id="rId${sheetCount + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`;
}

function workbookXml(sheets: SheetDraft[]): string {
  const entries = sheets
    .map(
      (sheet, index) =>
        `<sheet name="${escapeXml(sheetName(sheet.name, index))}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`,
    )
    .join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${entries}</sheets></workbook>`;
}

/** Excel rejects sheet names over 31 chars or containing : \ / ? * [ ] */
function sheetName(name: string, index: number): string {
  const cleaned = name.replace(/[:\\/?*[\]]/g, ' ').trim().slice(0, 31);
  return cleaned || `Sheet${index + 1}`;
}

/** Cell styles, each listed once and referred to by its position. */
class Styles {
  private readonly formats: string[] = [];
  private readonly cells = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'];

  idOf({ format, marked, bordered }: { format?: string; marked?: boolean; bordered?: boolean }): number {
    if (format === '0') format = undefined;
    if (!format && !marked && !bordered) return 0;
    if (format && !this.formats.includes(format)) this.formats.push(format);
    // Ids below 164 belong to Excel's built-in formats.
    const numFmtId = format ? 164 + this.formats.indexOf(format) : 0;
    const alignment = bordered ? '<alignment vertical="center" wrapText="1"/>' : '';
    const xf = `<xf numFmtId="${numFmtId}" fontId="0" fillId="${marked ? 2 : 0}" borderId="${bordered ? 1 : 0}" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1">${alignment}</xf>`;
    if (!this.cells.includes(xf)) this.cells.push(xf);
    return this.cells.indexOf(xf);
  }

  toXml(): string {
    const formats = this.formats
      .map((format, index) => `<numFmt numFmtId="${164 + index}" formatCode="${escapeXml(format)}"/>`)
      .join('');
    const sides = ['left', 'right', 'top', 'bottom']
      .map((side) => `<${side} style="thin"><color auto="1"/></${side}>`)
      .join('');
    return [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      formats && `<numFmts count="${this.formats.length}">${formats}</numFmts>`,
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>',
      // Excel reserves the first two fills.
      '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill></fills>',
      '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>',
      `<border>${sides}<diagonal/></border></borders>`,
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
      `<cellXfs count="${this.cells.length}">${this.cells.join('')}</cellXfs>`,
      '</styleSheet>',
    ].join('');
  }
}

const draftOf = (cell: string | CellDraft): CellDraft => (typeof cell === 'string' ? { text: cell } : cell);

function sheetXml({ rows, merges = [], widths = [] }: SheetDraft, styles: Styles): string {
  const mark = decimalMarkOf(rows.flatMap((cells) => cells.map((cell) => draftOf(cell).text)));

  const body = rows
    .map((cells, rowIndex) => {
      const row = rowIndex + 1;
      const content = cells
        .map((cell, columnIndex) => {
          const { text, marked, bordered } = draftOf(cell);
          const reference = `${indexToColumn(columnIndex)}${row}`;
          const number = readNumber(text, mark);
          const style = styles.idOf({ marked, bordered, format: number?.format });
          const styled = style > 0 ? ` s="${style}"` : '';

          if (text === '') return style > 0 ? `<c r="${reference}"${styled}/>` : '';
          if (number) return `<c r="${reference}"${styled}><v>${number.value}</v></c>`;

          // xml:space="preserve" keeps leading and trailing spaces, which
          // otherwise get silently stripped.
          return `<c r="${reference}"${styled} t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`;
        })
        .join('');

      return `<row r="${row}">${content}</row>`;
    })
    .join('');

  const columns = widths
    .map((width, index) => `<col min="${index + 1}" max="${index + 1}" width="${width}" customWidth="1"/>`)
    .join('');
  const merged = merges
    .map(({ row, column, rowSpan, columnSpan }) => {
      const end = `${indexToColumn(column + columnSpan - 1)}${row + rowSpan}`;
      return `<mergeCell ref="${indexToColumn(column)}${row + 1}:${end}"/>`;
    })
    .join('');

  return [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    columns && `<cols>${columns}</cols>`,
    `<sheetData>${body}</sheetData>`,
    merged && `<mergeCells count="${merges.length}">${merged}</mergeCells>`,
    '</worksheet>',
  ].join('');
}
