/** Cell addresses, formula references, and what happens to them when rows,
 * columns, and sheets change. Rows and columns are counted from 0. */

export const MAX_ROW = 1_048_575;
export const MAX_COL = 16_383;

export type Range = {
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
};

export function columnName(index: number): string {
  let name = '';
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26))
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return name;
}

export function columnIndex(name: string): number {
  let n = 0;
  for (let i = 0; i < name.length; i++)
    n = n * 26 + (name.charCodeAt(i) & 0xdf) - 64;
  return n - 1;
}

export const cellName = (row: number, column: number) =>
  `${columnName(column)}${row + 1}`;

export function parseCell(ref: string): [row: number, column: number] {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref);
  if (!m) return [0, 0];
  return [Number(m[2]) - 1, columnIndex(m[1]!)];
}

/** Reads A1, A1:B2, A:C, and 1:5. */
export function parseRange(ref: string): Range {
  const [a = '', b = a] = ref.replace(/\$/g, '').split(':');
  const part = (text: string) => {
    const m = /^([A-Za-z]*)(\d*)$/.exec(text);
    return {
      row: m?.[2] ? Number(m[2]) - 1 : undefined,
      column: m?.[1] ? columnIndex(m[1]) : undefined
    };
  };
  const from = part(a);
  const to = part(b);
  const rows = [from.row ?? 0, to.row ?? MAX_ROW];
  const columns = [from.column ?? 0, to.column ?? MAX_COL];
  return {
    startRow: Math.min(...rows),
    endRow: Math.max(...rows),
    startColumn: Math.min(...columns),
    endColumn: Math.max(...columns)
  };
}

export function rangeName(range: Range): string {
  const wholeColumns = range.startRow === 0 && range.endRow >= MAX_ROW;
  const wholeRows = range.startColumn === 0 && range.endColumn >= MAX_COL;
  if (wholeColumns && !wholeRows)
    return `${columnName(range.startColumn)}:${columnName(range.endColumn)}`;
  if (wholeRows && !wholeColumns)
    return `${range.startRow + 1}:${range.endRow + 1}`;
  const a = cellName(range.startRow, range.startColumn);
  const b = cellName(range.endRow, range.endColumn);
  return a === b ? a : `${a}:${b}`;
}

export const parseSqref = (sqref: string): Range[] =>
  sqref.split(/\s+/).filter(Boolean).map(parseRange);

export const sqrefName = (ranges: Range[]) => ranges.map(rangeName).join(' ');

export const intersects = (a: Range, b: Range) =>
  a.startRow <= b.endRow &&
  b.startRow <= a.endRow &&
  a.startColumn <= b.endColumn &&
  b.startColumn <= a.endColumn;

export const contains = (outer: Range, inner: Range) =>
  outer.startRow <= inner.startRow &&
  outer.endRow >= inner.endRow &&
  outer.startColumn <= inner.startColumn &&
  outer.endColumn >= inner.endColumn;

export function quoteSheet(name: string): string {
  // Names that look like a cell or R1C1 address need quotes too.
  return /^[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*$/.test(name) &&
    !/^[A-Za-z]{1,3}\d+$/.test(name) &&
    !/^(R|C|RC|R\d+C?\d*|C\d+)$/i.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}

type End = {
  /** undefined for a whole-column reference */
  row?: number;
  /** undefined for a whole-row reference */
  column?: number;
  rowFixed: boolean;
  columnFixed: boolean;
};

export type RefToken = {
  kind: 'ref';
  /** Prefix as written, such as 'Price list'! */
  prefix: string;
  /** undefined when the reference is to the formula's own sheet */
  sheet?: string;
  /** A second sheet for Sheet1:Sheet3!A1 */
  lastSheet?: string;
  external: boolean;
  from: End;
  to?: End;
  text: string;
};
export type FormulaToken =
  | RefToken
  | { kind: 'text'; text: string }
  | { kind: 'name'; text: string; prefix: string; sheet?: string }
  | { kind: 'table'; text: string; table: string }
  | { kind: 'function'; text: string };

const STRING = /"(?:[^"]|"")*"?/y;
const PREFIX =
  /(?:'((?:[^']|'')+)'|((?:\[\d+\])?[\w.\u00C0-\uFFFF]+(?::[\w.\u00C0-\uFFFF]+)?))!/y;
const CELL = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w.(\u00C0-\uFFFF!])/y;
const COLUMNS =
  /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w.(\u00C0-\uFFFF!])/y;
const ROWS = /(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w.])/y;
const WORD = /[A-Za-z_\\\u00C0-\uFFFF][\w.?\\\u00C0-\uFFFF]*/y;
const NUMBER = /\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+(?:[eE][+-]?\d+)?/y;
const ERROR = /#(?:REF!|N\/A|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!|SPILL!|CALC!)/y;

function match(regex: RegExp, text: string, at: number) {
  regex.lastIndex = at;
  return regex.exec(text);
}

function bracketEnd(text: string, at: number): number {
  let depth = 0;
  for (let i = at; i < text.length; i++) {
    const ch = text[i];
    if (ch === "'") i++;
    else if (ch === '[') depth++;
    else if (ch === ']' && --depth === 0) return i + 1;
  }
  return text.length;
}

/** Splits a formula into references, names, functions, and everything else. */
export function tokenize(formula: string): FormulaToken[] {
  const out: FormulaToken[] = [];
  let text = '';
  const flush = () => {
    if (text) out.push({ kind: 'text', text });
    text = '';
  };
  let at = 0;
  while (at < formula.length) {
    const ch = formula[at]!;
    if (ch === '"') {
      const m = match(STRING, formula, at)!;
      text += m[0];
      at += m[0].length;
      continue;
    }
    if (ch === '#') {
      const m = match(ERROR, formula, at);
      text += m ? m[0] : ch;
      at += m ? m[0].length : 1;
      continue;
    }
    let prefix = '';
    let sheet: string | undefined;
    let lastSheet: string | undefined;
    let external = false;
    const p = match(PREFIX, formula, at);
    if (p) {
      prefix = p[0];
      const name = p[1] !== undefined ? p[1].replace(/''/g, "'") : p[2]!;
      external = name.includes('[');
      const [first, last] = name.split(':');
      sheet = first;
      lastSheet = last;
    } else if (ch === '[') {
      const end = bracketEnd(formula, at);
      text += formula.slice(at, end);
      at = end;
      continue;
    }
    const start = at + prefix.length;
    const ref = readRef(formula, start);
    if (ref) {
      flush();
      out.push({
        kind: 'ref',
        prefix,
        sheet,
        lastSheet,
        external,
        from: ref.from,
        to: ref.to,
        text: prefix + formula.slice(start, ref.end)
      });
      at = ref.end;
      continue;
    }
    const word = match(WORD, formula, start);
    if (word) {
      const end = start + word[0].length;
      flush();
      if (formula[end] === '(')
        out.push({ kind: 'function', text: prefix + word[0] });
      else if (formula[end] === '[') {
        const close = bracketEnd(formula, end);
        out.push({
          kind: 'table',
          text: prefix + formula.slice(start, close),
          table: word[0]
        });
        at = close;
        continue;
      } else
        out.push({ kind: 'name', text: prefix + word[0], prefix, sheet });
      at = end;
      continue;
    }
    if (prefix) {
      text += prefix;
      at = start;
      continue;
    }
    const number = match(NUMBER, formula, at);
    text += number ? number[0] : ch;
    at += number ? number[0].length : 1;
  }
  flush();
  return out;
}

function readRef(
  formula: string,
  at: number
): { from: End; to?: End; end: number } | null {
  const cell = readCell(formula, at);
  if (cell) {
    if (formula[cell.end] === ':') {
      const other = readCell(formula, cell.end + 1);
      if (other) return { from: cell.ref, to: other.ref, end: other.end };
    }
    return { from: cell.ref, end: cell.end };
  }
  const columns = match(COLUMNS, formula, at);
  if (columns) {
    const a = columnIndex(columns[2]!);
    const b = columnIndex(columns[4]!);
    if (a <= MAX_COL && b <= MAX_COL)
      return {
        from: { column: a, columnFixed: !!columns[1], rowFixed: false },
        to: { column: b, columnFixed: !!columns[3], rowFixed: false },
        end: at + columns[0].length
      };
  }
  const rows = match(ROWS, formula, at);
  if (rows) {
    const a = Number(rows[2]) - 1;
    const b = Number(rows[4]) - 1;
    if (a >= 0 && b >= 0 && a <= MAX_ROW && b <= MAX_ROW)
      return {
        from: { row: a, rowFixed: !!rows[1], columnFixed: false },
        to: { row: b, rowFixed: !!rows[3], columnFixed: false },
        end: at + rows[0].length
      };
  }
  return null;
}

function readCell(formula: string, at: number) {
  const m = match(CELL, formula, at);
  if (!m) return null;
  const column = columnIndex(m[2]!);
  const row = Number(m[4]) - 1;
  if (column > MAX_COL || row < 0 || row > MAX_ROW) return null;
  return {
    ref: { row, column, rowFixed: !!m[3], columnFixed: !!m[1] } as End,
    end: at + m[0].length
  };
}

const endName = (end: End) =>
  (end.column === undefined
    ? ''
    : (end.columnFixed ? '$' : '') + columnName(end.column)) +
  (end.row === undefined ? '' : (end.rowFixed ? '$' : '') + (end.row + 1));

function refText(token: RefToken, from: End, to: End | undefined): string {
  return token.prefix + endName(from) + (to ? `:${endName(to)}` : '');
}

export function refRange(token: RefToken): Range {
  const to = token.to ?? token.from;
  const rows = [token.from.row ?? 0, to.row ?? MAX_ROW];
  const columns = [token.from.column ?? 0, to.column ?? MAX_COL];
  return {
    startRow: Math.min(...rows),
    endRow: Math.max(...rows),
    startColumn: Math.min(...columns),
    endColumn: Math.max(...columns)
  };
}

/** Moves relative references, as filling or a shared formula does. */
export function offsetFormula(
  formula: string,
  rows: number,
  columns: number
): string {
  if (!rows && !columns) return formula;
  const shift = (end: End): End | null => {
    const row =
      end.row === undefined || end.rowFixed ? end.row : end.row + rows;
    const column =
      end.column === undefined || end.columnFixed
        ? end.column
        : end.column + columns;
    if (row !== undefined && (row < 0 || row > MAX_ROW)) return null;
    if (column !== undefined && (column < 0 || column > MAX_COL)) return null;
    return { ...end, row, column };
  };
  return tokenize(formula)
    .map((token) => {
      if (token.kind !== 'ref') return token.text;
      const from = shift(token.from);
      const to = token.to ? shift(token.to) : undefined;
      return from && to !== null
        ? refText(token, from, to)
        : `${token.prefix}#REF!`;
    })
    .join('');
}

export type StructuralOp = {
  type: 'insert' | 'remove' | 'move';
  axis: 'row' | 'column';
  /** Univer sheet ID */
  sheet: string;
  at: number;
  count: number;
  /** For moves: the index the block lands before, counted before the move. */
  to?: number;
};

/** Where an index ends up, or null when it was removed. */
export function mapIndex(index: number, op: StructuralOp): number | null {
  const { at, count } = op;
  if (op.type === 'insert') return index >= at ? index + count : index;
  if (op.type === 'remove') {
    if (index < at) return index;
    return index < at + count ? null : index - count;
  }
  const to = op.to ?? at;
  if (index >= at && index < at + count)
    return to > at ? index - at + to - count : index - at + to;
  if (to > at) return index >= at + count && index < to ? index - count : index;
  return index >= to && index < at ? index + count : index;
}

/** Where a span ends up, growing and shrinking as Excel does it. */
export function mapSpan(
  start: number,
  end: number,
  op: StructuralOp,
  max: number
): [number, number] | null {
  // A whole row or column stays whole.
  if (start === 0 && end >= max) return [start, end];
  if (op.type === 'insert') {
    const from = mapIndex(start, op)!;
    return from > max ? null : [from, Math.min(max, mapIndex(end, op)!)];
  }
  if (op.type === 'remove') {
    const last = op.at + op.count - 1;
    if (start >= op.at && end <= last) return null;
    const from = start < op.at ? start : start > last ? start - op.count : op.at;
    const to = end > last ? end - op.count : end < op.at ? end : op.at - 1;
    return [from, to];
  }
  const last = op.at + op.count - 1;
  const inside = start >= op.at && end <= last;
  const target = op.to ?? op.at;
  if (
    !inside &&
    start <= op.at &&
    end >= last &&
    target >= start &&
    target <= end + 1
  )
    return [start, end];
  const a = mapIndex(start, op)!;
  const b = mapIndex(end, op)!;
  return a <= b ? [a, b] : [b, a];
}

export function mapRange(range: Range, op: StructuralOp): Range | null {
  if (op.axis === 'row') {
    const span = mapSpan(range.startRow, range.endRow, op, MAX_ROW);
    return span && { ...range, startRow: span[0], endRow: span[1] };
  }
  const span = mapSpan(range.startColumn, range.endColumn, op, MAX_COL);
  return span && { ...range, startColumn: span[0], endColumn: span[1] };
}

const same = (a: string | undefined, b: string) =>
  a?.toLowerCase() === b.toLowerCase();

/** Rewrites a formula after rows or columns of `opSheet` changed. */
export function applyOpToFormula(
  formula: string,
  hostSheet: string,
  opSheet: string,
  op: StructuralOp
): string {
  const max = op.axis === 'row' ? MAX_ROW : MAX_COL;
  let changed = false;
  const parts = tokenize(formula).map((token) => {
    if (
      token.kind !== 'ref' ||
      token.external ||
      token.lastSheet ||
      !same(token.sheet ?? hostSheet, opSheet)
    )
      return token.text;
    const a = token.from[op.axis];
    const b = (token.to ?? token.from)[op.axis];
    if (a === undefined || b === undefined) return token.text;
    const span = mapSpan(Math.min(a, b), Math.max(a, b), op, max);
    if (!span) {
      changed = true;
      return `${token.prefix}#REF!`;
    }
    const [low, high] = a <= b ? span : [span[1], span[0]];
    if (low === a && high === b) return token.text;
    changed = true;
    return refText(
      token,
      { ...token.from, [op.axis]: low },
      token.to && { ...token.to, [op.axis]: high }
    );
  });
  return changed ? parts.join('') : formula;
}

/** Rewrites sheet names after a rename; null means the sheet was deleted. */
export function renameSheetInFormula(
  formula: string,
  from: string,
  to: string | null
): string {
  if (!formula.toLowerCase().includes(from.toLowerCase().replace(/'/g, "''")))
    return formula;
  return tokenize(formula)
    .map((token) => {
      if (token.kind !== 'ref' && token.kind !== 'name') return token.text;
      if (!token.prefix) return token.text;
      const last = token.kind === 'ref' ? token.lastSheet : undefined;
      if (!same(token.sheet, from) && !same(last, from)) return token.text;
      const rest = token.text.slice(token.prefix.length);
      if (to === null) return last ? token.text : '#REF!';
      if (last) {
        const a = same(token.sheet, from) ? to : token.sheet!;
        const b = same(last, from) ? to : last;
        return `'${`${a}:${b}`.replace(/'/g, "''")}'!${rest}`;
      }
      return `${quoteSheet(to)}!${rest}`;
    })
    .join('');
}

const FUTURE_PREFIX = /_xlfn\.(?:_xlws\.)?|_xlws\.|_xlpm\./g;

/** The formula as people type it, without Excel's storage prefixes. */
export const displayFormula = (formula: string) =>
  formula.replace(FUTURE_PREFIX, '');

/** Puts formulas in 1 form so that spacing and quoting don't count. */
/**
 * A formula in 1 spelling, for comparing. A reference to `host`, the formula's
 * own sheet, reads the same with and without the sheet's name.
 */
export function normalizeFormula(formula: string, host?: string): string {
  return tokenize(displayFormula(formula).replace(/^=/, ''))
    .map((token) => {
      if (token.kind === 'text')
        return token.text
          .split(/("(?:[^"]|"")*")/)
          .map((part, i) => (i % 2 ? part : part.replace(/\s+/g, '')))
          .join('');
      if (token.kind === 'ref' || token.kind === 'name') {
        let rest = token.text.slice(token.prefix.length).toUpperCase();
        // A1:A1 is A1; the editor writes the short form.
        const [from, to] = rest.split(':');
        if (token.kind === 'ref' && token.from.row !== undefined && from === to)
          rest = from!;
        const last =
          token.kind === 'ref' && token.lastSheet ? `:${token.lastSheet}` : '';
        const own = !last && host !== undefined && same(token.sheet, host);
        return token.sheet && !own
          ? `'${token.sheet}${last}'!${rest}`.toUpperCase()
          : rest;
      }
      return token.text.replace(/\s+/g, '').toUpperCase();
    })
    .join('')
    // A lost reference is lost with or without the sheet it was on.
    .replace(/(?:'(?:[^']|'')+'|[\w.\u00C0-\uFFFF]+)!#REF!/g, '#REF!');
}
