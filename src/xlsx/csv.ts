import { cellStyle, plainValue } from './cells';
import { showValue } from './display';
import type { Cell, CellStyle, OpenedFile, Snapshot } from './types';
import { FileRefusedError } from './zip';

export type CsvReport = { separator: string; encoding: string };

/** Text from bytes: UTF-8 or UTF-16 when it says so, else Windows-1252. */
export function decodeText(bytes: Uint8Array): {
  text: string;
  encoding: string;
} {
  if (bytes[0] === 0xff && bytes[1] === 0xfe)
    return {
      text: new TextDecoder('utf-16le').decode(bytes.subarray(2)),
      encoding: 'UTF-16'
    };
  if (bytes[0] === 0xfe && bytes[1] === 0xff)
    return {
      text: new TextDecoder('utf-16be').decode(bytes.subarray(2)),
      encoding: 'UTF-16'
    };
  // Tab-separated exports without a mark still have a zero in every 2nd byte.
  let zeros = 0;
  const sample = Math.min(bytes.length, 1000);
  for (let i = 1; i < sample; i += 2) if (bytes[i] === 0) zeros++;
  if (sample > 20 && zeros > sample / 4)
    return {
      text: new TextDecoder('utf-16le').decode(bytes),
      encoding: 'UTF-16'
    };
  try {
    return {
      text: new TextDecoder('utf-8', { fatal: true }).decode(bytes),
      encoding: 'UTF-8'
    };
  } catch {
    return {
      text: new TextDecoder('windows-1252').decode(bytes),
      encoding: 'Windows-1252'
    };
  }
}

/** The separator that splits the first lines most evenly. */
export function detectSeparator(text: string): string {
  const said = /^sep=(.)\r?\n/i.exec(text);
  if (said) return said[1]!;
  let best = ',';
  let score = 0;
  for (const candidate of [',', ';', '\t', '|']) {
    const rows = parseCsv(text.slice(0, 20_000), candidate, 30);
    // The last row may be cut off by the sample.
    const widths = rows
      .slice(0, rows.length > 2 ? -1 : undefined)
      .filter((r) => r.length > 1 || r[0])
      .map((r) => r.length);
    const width = Math.max(0, ...widths);
    if (width < 2) continue;
    const even = widths.filter((w) => w === width).length / widths.length;
    const value = even * 100 + Math.min(width, 50);
    if (value > score) {
      score = value;
      best = candidate;
    }
  }
  return best;
}

export function parseCsv(
  text: string,
  separator: string,
  maxRows = Infinity
): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let at = 0;
  const { length } = text;
  while (at < length) {
    let value = '';
    if (text[at] === '"') {
      at++;
      for (;;) {
        const quote = text.indexOf('"', at);
        if (quote < 0) {
          value += text.slice(at);
          at = length;
          break;
        }
        value += text.slice(at, quote);
        at = quote + 1;
        if (text[at] !== '"') break;
        value += '"';
        at++;
      }
    }
    const start = at;
    while (
      at < length &&
      text[at] !== separator &&
      text[at] !== '\n' &&
      text[at] !== '\r'
    )
      at++;
    row.push(value + text.slice(start, at));
    if (text[at] === separator) {
      at++;
      if (at === length) row.push('');
      continue;
    }
    if (text[at] === '\r' && text[at + 1] === '\n') at++;
    at++;
    rows.push(row);
    row = [];
    if (rows.length >= maxRows) return rows;
  }
  if (row.length) rows.push(row);
  return rows;
}

/** Numbers become numbers; ZIP codes, phone numbers, and IDs stay text. */
export function csvCell(text: string): Cell | null {
  if (text === '') return null;
  const t = text.trim();
  if (/^-?(0|[1-9]\d{0,14})(\.\d+)?$/.test(t) && t.replace(/\D/g, '').length < 16)
    return { v: Number(t), t: 2 };
  if (/^(TRUE|FALSE)$/i.test(t)) return { v: /^t/i.test(t) ? 1 : 0, t: 3 };
  return { v: text.replace(/\r\n?/g, '\n'), t: 1 };
}

export function openCsv(
  bytes: Uint8Array,
  options: { name: string; maxCells: number }
): OpenedFile & { csv: CsvReport } {
  const { text, encoding } = decodeText(bytes);
  if (text.slice(0, 2000).includes('\u0000'))
    throw new FileRefusedError(
      'not-a-workbook',
      'This file isn’t text, so it can’t be read as .csv.'
    );
  const separator = detectSeparator(text);
  const rows = parseCsv(text.replace(/^sep=.\r?\n/i, ''), separator);
  const cellData: Record<number, Record<number, Cell>> = {};
  let cells = 0;
  let width = 0;
  rows.forEach((row, r) => {
    const target: Record<number, Cell> = {};
    row.forEach((value, c) => {
      const cell = csvCell(value);
      if (!cell) return;
      target[c] = cell;
      if (++cells > options.maxCells)
        throw new FileRefusedError(
          'too-many-cells',
          `This file has more than ${options.maxCells.toLocaleString('en-US')} cells with content, which is the limit here. Split it into smaller files and open those.`
        );
    });
    if (Object.keys(target).length) cellData[r] = target;
    width = Math.max(width, row.length);
  });
  const widths: Record<number, { w: number }> = {};
  for (let c = 0; c < Math.min(width, 60); c++) {
    let longest = 6;
    for (const row of rows.slice(0, 200))
      longest = Math.max(longest, Math.min(40, row[c]?.length ?? 0));
    widths[c] = { w: longest * 7 + 14 };
  }
  const id = 'sheet-1';
  const snapshot: Snapshot = {
    id: `wb-${crypto.randomUUID()}`,
    name: options.name,
    appVersion: '1.7.0',
    locale: 'enUS',
    styles: {},
    sheetOrder: [id],
    sheets: {
      [id]: {
        id,
        name: options.name.replace(/[\\/?*[\]:]/g, ' ').slice(0, 31) || 'Sheet1',
        rowCount: Math.max(rows.length + 100, 200),
        columnCount: Math.max(width + 10, 26),
        defaultColumnWidth: 80,
        defaultRowHeight: 20,
        cellData,
        rowData: {},
        columnData: widths
      }
    },
    resources: []
  };
  return {
    snapshot,
    activeSheet: id,
    csv: { separator, encoding },
    report: {
      sheets: [
        {
          id,
          name: snapshot.sheets[id]!.name,
          cells,
          formulas: 0,
          hidden: false
        }
      ],
      tables: [],
      notes: [],
      links: [],
      images: [],
      names: [],
      validations: [],
      conditionalFormats: [],
      charts: [],
      pivots: [],
      kept: []
    }
  };
}

/** A sign that makes a spreadsheet run the text as a formula. */
const RUNS = /^[\s]*[=+\-@\t\r]/;

export function csvText(
  value: string,
  options: { separator?: string; guard: boolean; isText: boolean }
): string {
  const separator = options.separator ?? ',';
  const text =
    options.guard && options.isText && RUNS.test(value) ? `'${value}` : value;
  return text.includes(separator) || /["\r\n]/.test(text)
    ? `"${text.replace(/"/g, '""')}"`
    : text;
}

/**
 * 1 sheet as .csv, with values as they're shown. `guard` puts a ' in front of
 * text that a spreadsheet would run as a formula; it's only on for text that
 * came from somebody else, because it changes the data.
 */
export function writeCsv(
  snapshot: Snapshot,
  sheetId: string,
  options: { guard: boolean }
): string {
  const sheet = snapshot.sheets[sheetId]!;
  let lastRow = -1;
  let lastColumn = -1;
  for (const [r, row] of Object.entries(sheet.cellData))
    for (const [c, cell] of Object.entries(row))
      if (plainValue(cell).type !== '') {
        lastRow = Math.max(lastRow, Number(r));
        lastColumn = Math.max(lastColumn, Number(c));
      }
  const lines: string[] = [];
  for (let r = 0; r <= lastRow; r++) {
    const line: string[] = [];
    for (let c = 0; c <= lastColumn; c++) {
      const cell = sheet.cellData[r]?.[c];
      const value = plainValue(cell);
      const style: CellStyle | undefined = cellStyle(cell, snapshot);
      line.push(
        csvText(showValue(value, style), {
          guard: options.guard,
          isText: value.type === 's'
        })
      );
    }
    lines.push(line.join(','));
  }
  // The mark tells Excel that the file is UTF-8.
  return `\uFEFF${lines.join('\r\n')}\r\n`;
}
