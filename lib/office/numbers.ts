/**
 * Tells numbers from text that merely consists of digits, for cells bound for
 * Excel.
 *
 * Writing "1.250" as it stands makes Excel read one and a quarter, and a NIP of
 * eighteen digits loses its last three, because Excel keeps fifteen. Both look
 * fine at a glance, so what a cell means has to be settled here.
 */

export type DecimalMark = ',' | '.';

export interface CellNumber {
  value: number;
  /** Excel format that shows the number the way it was printed. */
  format: string;
}

/** Longer runs of digits are account, phone, or employee numbers. */
const MAX_PLAIN_DIGITS = 11;
/** What Excel stores exactly. */
const MAX_DIGITS = 15;

/**
 * Which mark separates decimals, judging by the numbers that can be read only
 * one way. Indonesian usage wins when there is nothing to go by.
 */
export function decimalMarkOf(texts: Iterable<string>): DecimalMark {
  let commas = 0;
  let points = 0;
  for (const text of texts) {
    const comma = parse(text, ',') !== null;
    const point = parse(text, '.') !== null;
    if (comma && !point) commas++;
    if (point && !comma) points++;
  }
  return points > commas ? '.' : ',';
}

export function readNumber(text: string, mark: DecimalMark): CellNumber | null {
  return parse(text, mark) ?? parse(text, mark === ',' ? '.' : ',');
}

function parse(text: string, mark: DecimalMark): CellNumber | null {
  const match = /^(-?)(Rp\.? ?)?(-?)(\d[\d.,]*)( ?%)?$/i.exec(text.trim());
  if (!match) return null;
  const [, before, currency, after, digits, percent] = match;
  if ((before && after) || (currency && percent)) return null;

  const [d, g] = mark === ',' ? [',', '\\.'] : ['\\.', ','];
  const plain = new RegExp(`^(0|[1-9]\\d*)(?:${d}(\\d+))?$`).exec(digits);
  const grouped = new RegExp(`^([1-9]\\d{0,2}(?:${g}\\d{3})+)(?:${d}(\\d+))?$`).exec(digits);
  const [, integer, fraction = ''] = grouped ?? plain ?? [];
  if (integer === undefined) return null;

  const whole = integer.replace(/\D/g, '');
  if (whole.length + fraction.length > MAX_DIGITS) return null;
  if (!grouped && !fraction && whole.length > MAX_PLAIN_DIGITS) return null;

  const size = Number(`${whole}.${fraction || 0}`);
  const value = before || after ? -size : size;
  const shape = (grouped ? '#,##0' : '0') + (fraction ? `.${'0'.repeat(fraction.length)}` : '');
  return {
    value: percent ? Number((value / 100).toPrecision(MAX_DIGITS)) : value,
    format: percent ? `${shape}%` : currency ? `"${currency.trim()}${/ $/.test(currency) ? ' ' : ''}"${shape}` : shape,
  };
}
