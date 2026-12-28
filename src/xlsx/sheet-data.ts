import { cellName, parseCell } from './refs';
import { decodeXml } from './xml';

/** Fast scanning of <sheetData>, which can hold hundreds of thousands of cells. */

export type RawCell = {
  column: number;
  /** Attributes as written, without r */
  attrs: string;
  inner: string;
};

export type RawRow = {
  index: number;
  attrs: string;
  /** The row exactly as in the file; null once it has been changed */
  raw: string | null;
  body: string;
  cells: RawCell[] | null;
};

/** Reads 1 attribute from a tag's attribute text. */
export function attribute(attrs: string, name: string): string | undefined {
  const key = ` ${name}=`;
  const at = attrs.indexOf(key);
  if (at < 0) return undefined;
  const start = at + key.length;
  const quote = attrs[start]!;
  const end = attrs.indexOf(quote, start + 1);
  const value = attrs.slice(start + 1, end);
  return value.includes('&') ? decodeXml(value) : value;
}

export function setAttribute(
  attrs: string,
  name: string,
  value: string | number | undefined
): string {
  const without = attrs.replace(
    new RegExp(`\\s${name}=("[^"]*"|'[^']*')`),
    ''
  );
  return value === undefined ? without : `${without} ${name}="${value}"`;
}

const SPACE = /\s/;

/** Finds the next element called `tag`, returning its parts. */
function nextElement(text: string, tag: string, from: number) {
  const mark = `<${tag}`;
  let at = text.indexOf(mark, from);
  while (at >= 0) {
    const ch = text[at + mark.length]!;
    if (ch === '>' || ch === '/' || SPACE.test(ch)) break;
    at = text.indexOf(mark, at + 1);
  }
  if (at < 0) return null;
  const close = text.indexOf('>', at);
  const empty = text[close - 1] === '/';
  const attrs = text
    .slice(at + mark.length, empty ? close - 1 : close)
    .trimEnd()
    .replace(/[\n\r\t]/g, ' ');
  if (empty) return { start: at, end: close + 1, attrs, inner: '' };
  const finish = text.indexOf(`</${tag}>`, close);
  if (finish < 0) throw new Error(`Unclosed ${tag}`);
  return {
    start: at,
    end: finish + tag.length + 3,
    attrs,
    inner: text.slice(close + 1, finish)
  };
}

export function parseCells(
  body: string,
  prefix: string,
  into: (cell: RawCell) => void
): void {
  let at = 0;
  let column = -1;
  for (;;) {
    const found = nextElement(body, `${prefix}c`, at);
    if (!found) return;
    at = found.end;
    const ref = attribute(found.attrs, 'r');
    column = ref ? parseCell(ref)[1] : column + 1;
    into({
      column,
      attrs: ref ? setAttribute(found.attrs, 'r', undefined) : found.attrs,
      inner: found.inner
    });
  }
}

/** Quickly reads the inner text of <f> or <v> inside a cell. */
export function innerElement(
  inner: string,
  tag: string
): { attrs: string; text: string } | null {
  const found = nextElement(inner, tag, 0);
  return found && { attrs: found.attrs, text: found.inner };
}

export class SheetData {
  rows: RawRow[] = [];
  private byIndex = new Map<number, RawRow>();
  changed = false;

  constructor(
    raw: string,
    readonly prefix: string
  ) {
    let at = 0;
    let index = -1;
    for (;;) {
      const found = nextElement(raw, `${prefix}row`, at);
      if (!found) break;
      const r = attribute(found.attrs, 'r');
      index = r ? Number(r) - 1 : index + 1;
      this.rows.push({
        index,
        attrs: setAttribute(found.attrs, 'r', undefined),
        raw: raw.slice(found.start, found.end),
        body: found.inner,
        cells: null
      });
      at = found.end;
    }
    this.reindex();
  }

  private reindex() {
    this.byIndex = new Map(this.rows.map((row) => [row.index, row]));
  }

  row(index: number): RawRow | undefined {
    return this.byIndex.get(index);
  }

  cells(row: RawRow): RawCell[] {
    if (!row.cells) {
      const cells: RawCell[] = [];
      parseCells(row.body, this.prefix, (cell) => cells.push(cell));
      row.cells = cells;
    }
    return row.cells;
  }

  cell(row: number, column: number): RawCell | undefined {
    const found = this.row(row);
    return found && this.cells(found).find((c) => c.column === column);
  }

  touch(row: RawRow): void {
    this.cells(row);
    row.raw = null;
    this.changed = true;
  }

  /** The row, created in order when the file has none. */
  ensureRow(index: number): RawRow {
    const found = this.byIndex.get(index);
    if (found) return found;
    const row: RawRow = { index, attrs: '', raw: null, body: '', cells: [] };
    let low = 0;
    let high = this.rows.length;
    while (low < high) {
      const mid = (low + high) >> 1;
      if (this.rows[mid]!.index < index) low = mid + 1;
      else high = mid;
    }
    this.rows.splice(low, 0, row);
    this.byIndex.set(index, row);
    this.changed = true;
    return row;
  }

  ensureCell(index: number, column: number): RawCell {
    const row = this.ensureRow(index);
    this.touch(row);
    const cells = this.cells(row);
    let at = cells.findIndex((c) => c.column >= column);
    if (at < 0) at = cells.length;
    if (cells[at]?.column === column) return cells[at]!;
    // An empty cell takes the look of its row, as it does in Excel.
    const s = /^(1|true)$/.test(attribute(row.attrs, 'customFormat') ?? '')
      ? attribute(row.attrs, 's')
      : undefined;
    const cell: RawCell = { column, attrs: s ? ` s="${s}"` : '', inner: '' };
    cells.splice(at, 0, cell);
    return cell;
  }

  removeCell(index: number, column: number): void {
    const row = this.row(index);
    if (!row) return;
    this.touch(row);
    row.cells = row.cells!.filter((c) => c.column !== column);
  }

  /** Gives every row a new index; rows mapped to null are dropped. */
  remapRows(map: (index: number) => number | null): void {
    const rows: RawRow[] = [];
    for (const row of this.rows) {
      const index = map(row.index);
      if (index === null) this.changed = true;
      else {
        if (index !== row.index) {
          this.touch(row);
          row.index = index;
        }
        rows.push(row);
      }
    }
    this.rows = rows.sort((a, b) => a.index - b.index);
    this.reindex();
  }

  remapColumns(map: (index: number) => number | null): void {
    for (const row of this.rows) {
      const cells = this.cells(row);
      if (cells.every((c) => map(c.column) === c.column)) continue;
      this.touch(row);
      row.cells = cells
        .flatMap((c) => {
          const column = map(c.column);
          return column === null ? [] : [{ ...c, column }];
        })
        .sort((a, b) => a.column - b.column);
      row.attrs = setAttribute(row.attrs, 'spans', undefined);
    }
  }

  serialize(): string {
    const p = this.prefix;
    let out = '';
    for (const row of this.rows) {
      if (row.raw !== null) {
        out += row.raw;
        continue;
      }
      // spans is a hint; a wrong one is worse than none.
      const attrs = setAttribute(row.attrs, 'spans', undefined);
      out += `<${p}row r="${row.index + 1}"${attrs}`;
      const cells = this.cells(row);
      if (!cells.length) {
        out += '/>';
        continue;
      }
      out += '>';
      for (const cell of cells) {
        out += `<${p}c r="${cellName(row.index, cell.column)}"${cell.attrs}`;
        out += cell.inner ? `>${cell.inner}</${p}c>` : '/>';
      }
      out += `</${p}row>`;
    }
    return out;
  }
}
