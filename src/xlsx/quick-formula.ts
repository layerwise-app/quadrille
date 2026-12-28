import { lex } from './formula-check';
import { displayFormula, MAX_COL, MAX_ROW, tokenize, type Range, type RefToken } from './refs';

/**
 * Works out a formula at once from the values that are in the cells already.
 * Conditional formats use it until the background calculation is done. It
 * knows the functions such rules use, and gives up (`undefined`) on the rest
 * instead of guessing.
 */
export class FormulaError {
  constructor(readonly code: string) {}
}
export type Value = string | number | boolean | null | FormulaError;

export type Cells = {
  /** A cell's value; no sheet name means the formula's own sheet. */
  value(sheet: string | undefined, row: number, column: number): Value;
  /** How many rows and columns can hold something, or null for no such sheet. */
  size(sheet: string | undefined): { rows: number; columns: number } | null;
  /** What a name stands for, as a formula. */
  name(name: string): string | undefined;
  /** The rows of data in a table's column. */
  column(table: string, column: string): { sheet: string; range: Range } | undefined;
};
/** Where the formula is, and how far it was carried from where it's written. */
export type Place = { row: number; column: number; down: number; right: number };

class Area {
  constructor(
    readonly sheet: string | undefined,
    readonly top: number,
    readonly left: number,
    readonly bottom: number,
    readonly right: number
  ) {}
}
type Result = Value | Area;
type Run = { cells: Cells; at: Place; left: number; depth: number };
type Node = (run: Run) => Result;

/** The formula needs something this file doesn't know. */
const UNKNOWN = Symbol('unknown');
const giveUp = (): never => {
  throw UNKNOWN;
};
const fail = (code: string): never => {
  throw new FormulaError(code);
};

/** Cells 1 result may read, so that a rule never holds up drawing. */
const MAX_READS = 200_000;

// Values ------------------------------------------------------------------

function read(run: Run, sheet: string | undefined, row: number, column: number): Value {
  if (--run.left < 0) giveUp();
  return run.cells.value(sheet, row, column);
}

/** 1 value, as an operator or most functions take it. */
function scalar(run: Run, result: Result): Value {
  if (!(result instanceof Area)) return result;
  // More cells would make an array.
  if (result.top !== result.bottom || result.left !== result.right) giveUp();
  return read(run, result.sheet, result.top, result.left);
}

const EPOCH = Date.UTC(1899, 11, 30);
const DAY = 86_400_000;

function number(value: Value): number {
  if (value instanceof FormulaError) throw value;
  if (typeof value === 'number') return value;
  if (typeof value === 'boolean') return value ? 1 : 0;
  if (value === null) return 0;
  if (/^\s*[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?\s*$/i.test(value)) return Number(value);
  // Dates, money, and percents as text depend on the language.
  if (/\d/.test(value)) giveUp();
  return fail('#VALUE!');
}
function text(value: Value): string {
  if (value instanceof FormulaError) throw value;
  if (value === null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return typeof value === 'number' ? String(Number(value.toPrecision(15))) : value;
}
function truth(value: Value): boolean {
  if (value instanceof FormulaError) throw value;
  if (typeof value === 'string') {
    if (/^true$/i.test(value)) return true;
    if (/^false$/i.test(value)) return false;
    return fail('#VALUE!');
  }
  return Boolean(value);
}
const finite = (n: number) => (Number.isFinite(n) ? n : fail('#NUM!'));

const collator = new Intl.Collator('en-US', { sensitivity: 'accent' });
const rank = (value: Value) =>
  typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : 2;
function compare(a: Value, b: Value): number {
  if (a instanceof FormulaError) throw a;
  if (b instanceof FormulaError) throw b;
  const blank = (other: Value): Value =>
    typeof other === 'string' ? '' : typeof other === 'boolean' ? false : 0;
  const x = a ?? blank(b);
  const y = b ?? blank(a);
  if (rank(x) !== rank(y)) return rank(x) - rank(y);
  if (typeof x === 'string') {
    const y2 = y as string;
    return x.toLowerCase() === y2.toLowerCase() ? 0 : collator.compare(x, y2) || (x < y2 ? -1 : 1);
  }
  // Excel compares 15 digits.
  return Number(Number(x).toPrecision(15)) - Number(Number(y).toPrecision(15));
}

// Criteria, as in COUNTIF ---------------------------------------------------

const pattern = (mask: string, whole: boolean) => {
  let source = '';
  for (let i = 0; i < mask.length; i++) {
    const ch = mask[i]!;
    if (ch === '~' && /[*?~]/.test(mask[i + 1] ?? '')) source += `\\${mask[++i]}`;
    else if (ch === '*') source += '[\\s\\S]*?';
    else if (ch === '?') source += '[\\s\\S]';
    else source += ch.replace(/[\\^$.*+?()[\]{}|/-]/g, '\\$&');
  }
  return new RegExp(whole ? `^${source}$` : source, 'i');
};

function criterion(value: Value): (cell: Value) => boolean {
  if (value instanceof FormulaError) {
    const { code } = value;
    return (cell) => cell instanceof FormulaError && cell.code === code;
  }
  if (value === null) value = 0;
  if (typeof value !== 'string') {
    const wanted = value;
    return (cell) => typeof cell === typeof wanted && compare(cell, wanted) === 0;
  }
  const [, operator = '', rest = ''] = /^(<=|>=|<>|[<>=])?([\s\S]*)$/.exec(value)!;
  const asNumber = /^\s*[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?\s*$/i.test(rest)
    ? Number(rest)
    : /^(true|false)$/i.test(rest)
      ? /^true$/i.test(rest)
      : null;
  // A date or a percent as text
  if (asNumber === null && /^\s*[-+$]?\d[\d.,/:-]*\s*%?\s*$/.test(rest)) giveUp();
  const equal = (() => {
    if (asNumber !== null)
      return (cell: Value) =>
        typeof cell === typeof asNumber
          ? compare(cell, asNumber) === 0
          : typeof cell === 'string' && cell.trim() !== '' && Number(cell) === asNumber;
    if (rest === '')
      return (cell: Value) => cell === null || (operator === '' && cell === '');
    const mask = pattern(rest, true);
    return (cell: Value) => typeof cell === 'string' && mask.test(cell);
  })();
  if (operator === '' || operator === '=') return equal;
  if (operator === '<>') return (cell) => !equal(cell);
  const wanted = asNumber ?? rest;
  return (cell) => {
    if (typeof cell !== typeof wanted) return false;
    const order = compare(cell, wanted);
    if (operator === '<') return order < 0;
    if (operator === '>') return order > 0;
    return operator === '<=' ? order <= 0 : order >= 0;
  };
}

// Functions -----------------------------------------------------------------

type Call = { run: Run; args: (Node | null)[] };

const result = ({ run, args }: Call, i: number): Result => args[i]?.(run) ?? null;
/** An argument's value; errors stop the function. */
function value(call: Call, i: number): Value {
  const v = scalar(call.run, result(call, i));
  if (v instanceof FormulaError) throw v;
  return v;
}
const num = (call: Call, i: number, otherwise = 0) =>
  i < call.args.length ? number(value(call, i)) : otherwise;
const str = (call: Call, i: number, otherwise = '') =>
  i < call.args.length ? text(value(call, i)) : otherwise;
function area(call: Call, i: number): Area {
  const a = result(call, i);
  if (a instanceof FormulaError) throw a;
  return a instanceof Area ? a : giveUp();
}
/** An argument's value, or the error it gives. */
function settled(call: Call, i: number): Value {
  try {
    return scalar(call.run, result(call, i));
  } catch (error) {
    if (error instanceof FormulaError) return error;
    throw error;
  }
}

const height = (a: Area) => a.bottom - a.top + 1;
const width = (a: Area) => a.right - a.left + 1;

/** The values in an area, without the empty end of whole columns and rows. */
function* inside(run: Run, a: Area): Generator<Value> {
  const size = run.cells.size(a.sheet) ?? fail('#REF!');
  const bottom = Math.min(a.bottom, size.rows - 1);
  const right = Math.min(a.right, size.columns - 1);
  for (let r = a.top; r <= bottom; r++)
    for (let c = a.left; c <= right; c++) yield read(run, a.sheet, r, c);
}

/** All numbers: in areas text and true or false don't count. */
function numbers(call: Call, from = 0): number[] {
  const out: number[] = [];
  for (let i = from; i < call.args.length; i++) {
    const a = result(call, i);
    if (a instanceof Area) {
      for (const v of inside(call.run, a)) {
        if (v instanceof FormulaError) throw v;
        if (typeof v === 'number') out.push(v);
      }
    } else out.push(number(a));
  }
  return out;
}

function truths(call: Call): boolean[] {
  const out: boolean[] = [];
  for (let i = 0; i < call.args.length; i++) {
    const a = result(call, i);
    if (a instanceof Area) {
      for (const v of inside(call.run, a)) {
        if (v instanceof FormulaError) throw v;
        if (v !== null && typeof v !== 'string') out.push(Boolean(v));
      }
    } else out.push(truth(a));
  }
  return out.length ? out : fail('#VALUE!');
}

/** Visits the rows of a COUNTIFS or SUMIFS where every pair fits. */
function matching(call: Call, from: number, visit: (row: number, column: number) => void) {
  const pairs: { area: Area; fits: (cell: Value) => boolean }[] = [];
  for (let i = from; i < call.args.length; i += 2)
    pairs.push({ area: area(call, i), fits: criterion(settled(call, i + 1)) });
  const first = pairs[0] ?? giveUp();
  if (
    pairs.some((p) => height(p.area) !== height(first.area) || width(p.area) !== width(first.area))
  )
    fail('#VALUE!');
  let rows = 0;
  let columns = 0;
  for (const { area: a } of pairs) {
    const size = call.run.cells.size(a.sheet) ?? fail('#REF!');
    rows = Math.max(rows, Math.min(height(a), size.rows - a.top));
    columns = Math.max(columns, Math.min(width(a), size.columns - a.left));
  }
  // Whole columns would count the empty rows below the sheet as well.
  if (pairs.every((p) => p.fits(null)) && (rows < height(first.area) || columns < width(first.area)))
    giveUp();
  for (let r = 0; r < rows; r++)
    for (let c = 0; c < columns; c++)
      if (pairs.every((p) => p.fits(read(call.run, p.area.sheet, p.area.top + r, p.area.left + c))))
        visit(r, c);
}

function added(call: Call, target: Area, from: number): { sum: number; count: number } {
  let sum = 0;
  let count = 0;
  matching(call, from, (r, c) => {
    const v = read(call.run, target.sheet, target.top + r, target.left + c);
    if (v instanceof FormulaError) throw v;
    if (typeof v !== 'number') return;
    sum += v;
    count++;
  });
  return { sum, count };
}
/** SUMIF and AVERAGEIF: the numbers may be the area that is checked. */
function addedIf(call: Call) {
  const target = area(call, call.args.length > 2 ? 2 : 0);
  return added({ run: call.run, args: call.args.slice(0, 2) }, target, 0);
}

const date = (serial: number) => {
  if (serial < 0) fail('#NUM!');
  // Excel has a February 29, 1900, that didn't exist.
  if (serial < 61) giveUp();
  return new Date(EPOCH + Math.floor(serial) * DAY);
};
const serial = (year: number, month: number, day: number) => {
  const days = (Date.UTC(year, month, day) - EPOCH) / DAY;
  return days < 61 ? giveUp() : days;
};
const months = (call: Call, end: boolean) => {
  const from = date(num(call, 0));
  const year = from.getUTCFullYear();
  const month = from.getUTCMonth() + Math.trunc(num(call, 1));
  const last = new Date(Date.UTC(year, month + 1, 0)).getUTCDate();
  return serial(year, month, end ? last : Math.min(from.getUTCDate(), last));
};
const now = () => {
  const d = new Date();
  return (d.getTime() - d.getTimezoneOffset() * 60_000 - EPOCH) / DAY;
};

function rounded(call: Call, how: (n: number) => number): number {
  const n = num(call, 0);
  const digits = Math.trunc(num(call, 1));
  const size = Math.abs(n);
  // Moves the point in text, so that 1.005 rounds as it reads.
  const move = (x: number, by: number) => {
    const [digitsOf, power = '0'] = String(x).split('e');
    return Number(`${digitsOf}e${Number(power) + by}`);
  };
  const shifted = Number(move(Number(size.toPrecision(15)), digits).toPrecision(15));
  return Math.sign(n) * move(how(shifted), -digits) || 0;
}

function find(call: Call, exact: boolean): number {
  const what = str(call, 0);
  const where = str(call, 1);
  const from = Math.trunc(num(call, 2, 1)) - 1;
  if (from < 0 || from > where.length) fail('#VALUE!');
  const rest = where.slice(from);
  const at = exact ? rest.indexOf(what) : rest.search(pattern(what, false));
  return at < 0 ? fail('#VALUE!') : from + at + 1;
}

/** The place of a value in a row or column of cells, counted from 0. */
function position(call: Call, wanted: Value, a: Area, type: number): number {
  if (wanted === null) wanted = 0;
  const { run } = call;
  const down = width(a) === 1;
  if (!down && height(a) !== 1) fail('#N/A');
  const size = run.cells.size(a.sheet) ?? fail('#REF!');
  const count = down
    ? Math.min(height(a), size.rows - a.top)
    : Math.min(width(a), size.columns - a.left);
  const mask =
    type === 0 && typeof wanted === 'string' && /[*?~]/.test(wanted) ? pattern(wanted, true) : null;
  // Which text comes first depends on the language.
  if (type !== 0 && typeof wanted === 'string') giveUp();
  let found = -1;
  let past = false;
  for (let i = 0; i < count; i++) {
    const v = read(run, a.sheet, a.top + (down ? i : 0), a.left + (down ? 0 : i));
    if (typeof v !== typeof wanted || v === null) continue;
    const order = mask ? (mask.test(v as string) ? 0 : 1) : compare(v, wanted);
    if (type === 0) {
      if (order === 0) return i;
    } else if (type > 0 ? order > 0 : order < 0) past = true;
    // Out of order: Excel's search would land somewhere else.
    else if (past) giveUp();
    else found = i;
  }
  return found < 0 ? fail('#N/A') : found;
}

function lookup(call: Call, down: boolean): Value {
  const wanted = value(call, 0);
  const a = area(call, 1);
  const index = Math.trunc(num(call, 2)) - 1;
  if (index < 0) fail('#VALUE!');
  if (index >= (down ? width(a) : height(a))) fail('#REF!');
  const near = call.args.length < 4 || truth(value(call, 3));
  const keys = down
    ? new Area(a.sheet, a.top, a.left, a.bottom, a.left)
    : new Area(a.sheet, a.top, a.left, a.top, a.right);
  const at = position(call, wanted, keys, near ? 1 : 0);
  return read(call.run, a.sheet, a.top + (down ? at : index), a.left + (down ? index : at));
}

const kind = (test: (v: Value) => boolean) => (call: Call) => test(settled(call, 0));
const nth = (call: Call, order: (a: number, b: number) => number) => {
  const list = numbers({ run: call.run, args: call.args.slice(0, 1) }).sort(order);
  return list[Math.ceil(num(call, 1)) - 1] ?? fail('#NUM!');
};

const FUNCTIONS: Record<string, (call: Call) => Result> = {
  TRUE: () => true,
  FALSE: () => false,
  PI: () => Math.PI,
  NA: () => fail('#N/A'),
  IF: (c) =>
    truth(value(c, 0)) ? (c.args.length > 1 ? result(c, 1) : true) : c.args.length > 2 ? result(c, 2) : false,
  IFERROR: (c) => {
    const v = settled(c, 0);
    return v instanceof FormulaError ? result(c, 1) : v;
  },
  IFNA: (c) => {
    const v = settled(c, 0);
    return v instanceof FormulaError && v.code === '#N/A' ? result(c, 1) : v;
  },
  CHOOSE: (c) => {
    const i = Math.trunc(num(c, 0));
    return i < 1 || i >= c.args.length ? fail('#VALUE!') : result(c, i);
  },
  AND: (c) => truths(c).every(Boolean),
  OR: (c) => truths(c).some(Boolean),
  XOR: (c) => truths(c).filter(Boolean).length % 2 === 1,
  NOT: (c) => !truth(value(c, 0)),
  ISERROR: kind((v) => v instanceof FormulaError),
  ISERR: kind((v) => v instanceof FormulaError && v.code !== '#N/A'),
  ISNA: kind((v) => v instanceof FormulaError && v.code === '#N/A'),
  ISBLANK: kind((v) => v === null),
  ISNUMBER: kind((v) => typeof v === 'number'),
  ISTEXT: kind((v) => typeof v === 'string'),
  ISNONTEXT: kind((v) => typeof v !== 'string'),
  ISLOGICAL: kind((v) => typeof v === 'boolean'),
  ISEVEN: (c) => Math.trunc(num(c, 0)) % 2 === 0,
  ISODD: (c) => Math.trunc(num(c, 0)) % 2 !== 0,
  N: (c) => {
    const v = value(c, 0);
    return typeof v === 'string' || v === null ? 0 : Number(v);
  },
  T: (c) => {
    const v = value(c, 0);
    return typeof v === 'string' ? v : '';
  },
  LEN: (c) => str(c, 0).length,
  LEFT: (c) => {
    const n = num(c, 1, 1);
    return n < 0 ? fail('#VALUE!') : str(c, 0).slice(0, Math.trunc(n));
  },
  RIGHT: (c) => {
    const n = Math.trunc(num(c, 1, 1));
    const s = str(c, 0);
    return n < 0 ? fail('#VALUE!') : s.slice(Math.max(0, s.length - n));
  },
  MID: (c) => {
    const from = Math.trunc(num(c, 1)) - 1;
    const n = Math.trunc(num(c, 2));
    return from < 0 || n < 0 ? fail('#VALUE!') : str(c, 0).slice(from, from + n);
  },
  TRIM: (c) => str(c, 0).replace(/ +/g, ' ').replace(/^ | $/g, ''),
  UPPER: (c) => str(c, 0).toUpperCase(),
  LOWER: (c) => str(c, 0).toLowerCase(),
  EXACT: (c) => str(c, 0) === str(c, 1),
  CONCATENATE: (c) => c.args.map((_, i) => str(c, i)).join(''),
  SEARCH: (c) => find(c, false),
  FIND: (c) => find(c, true),
  VALUE: (c) => number(value(c, 0)),
  ABS: (c) => Math.abs(num(c, 0)),
  SIGN: (c) => Math.sign(num(c, 0)),
  INT: (c) => Math.floor(num(c, 0)),
  SQRT: (c) => finite(Math.sqrt(num(c, 0))),
  MOD: (c) => {
    const by = num(c, 1);
    if (by === 0) fail('#DIV/0!');
    const n = num(c, 0);
    return n - by * Math.floor(n / by);
  },
  ROUND: (c) => rounded(c, Math.round),
  ROUNDUP: (c) => rounded(c, Math.ceil),
  ROUNDDOWN: (c) => rounded(c, Math.floor),
  TODAY: () => Math.floor(now()),
  NOW: now,
  DATE: (c) => {
    const year = Math.trunc(num(c, 0));
    if (year < 0 || year > 9999) fail('#NUM!');
    if (year === 0 || year === 1900) giveUp();
    return serial(
      year < 1900 ? year + 1900 : year,
      Math.trunc(num(c, 1)) - 1,
      Math.trunc(num(c, 2))
    );
  },
  YEAR: (c) => date(num(c, 0)).getUTCFullYear(),
  MONTH: (c) => {
    const n = num(c, 0);
    // An empty cell is January 0, 1900.
    return n >= 0 && n < 32 ? 1 : date(n).getUTCMonth() + 1;
  },
  DAY: (c) => {
    const n = num(c, 0);
    return n >= 0 && n < 32 ? Math.floor(n) : date(n).getUTCDate();
  },
  WEEKDAY: (c) => {
    const day = date(num(c, 0)).getUTCDay();
    const type = Math.trunc(num(c, 1, 1));
    if (type === 1) return day + 1;
    if (type === 2) return ((day + 6) % 7) + 1;
    if (type === 3) return (day + 6) % 7;
    return type >= 11 && type <= 17 ? ((day + 17 - type + 1) % 7) + 1 : fail('#NUM!');
  },
  EDATE: (c) => months(c, false),
  EOMONTH: (c) => months(c, true),
  ROW: (c) => (c.args.length ? area(c, 0).top : c.run.at.row + c.run.at.down) + 1,
  COLUMN: (c) => (c.args.length ? area(c, 0).left : c.run.at.column + c.run.at.right) + 1,
  ROWS: (c) => height(area(c, 0)),
  COLUMNS: (c) => width(area(c, 0)),
  SUM: (c) => numbers(c).reduce((a, b) => a + b, 0),
  AVERAGE: (c) => {
    const list = numbers(c);
    return list.length ? list.reduce((a, b) => a + b, 0) / list.length : fail('#DIV/0!');
  },
  MIN: (c) => numbers(c).reduce((a, b) => Math.min(a, b), Infinity),
  MAX: (c) => numbers(c).reduce((a, b) => Math.max(a, b), -Infinity),
  MEDIAN: (c) => {
    const list = numbers(c).sort((a, b) => a - b);
    if (!list.length) fail('#NUM!');
    const half = list.length >> 1;
    return list.length % 2 ? list[half]! : (list[half - 1]! + list[half]!) / 2;
  },
  LARGE: (c) => nth(c, (a, b) => b - a),
  SMALL: (c) => nth(c, (a, b) => a - b),
  COUNT: (c) => {
    let n = 0;
    for (const v of inside(c.run, c.args.length === 1 ? area(c, 0) : giveUp()))
      if (typeof v === 'number') n++;
    return n;
  },
  COUNTA: (c) => {
    let n = 0;
    c.args.forEach((_, i) => {
      for (const v of inside(c.run, area(c, i))) if (v !== null) n++;
    });
    return n;
  },
  COUNTBLANK: (c) => {
    const a = area(c, 0);
    let filled = 0;
    for (const v of inside(c.run, a)) if (v !== null && v !== '') filled++;
    return height(a) * width(a) - filled;
  },
  COUNTIF: (c) => FUNCTIONS.COUNTIFS!(c),
  COUNTIFS: (c) => {
    let n = 0;
    matching(c, 0, () => n++);
    return n;
  },
  SUMIF: (c) => addedIf(c).sum,
  AVERAGEIF: (c) => {
    const { sum, count } = addedIf(c);
    return count ? sum / count : fail('#DIV/0!');
  },
  SUMIFS: (c) => added(c, area(c, 0), 1).sum,
  AVERAGEIFS: (c) => {
    const { sum, count } = added(c, area(c, 0), 1);
    return count ? sum / count : fail('#DIV/0!');
  },
  MATCH: (c) => position(c, value(c, 0), area(c, 1), Math.sign(num(c, 2, 1))) + 1,
  INDEX: (c) => {
    if (c.args.length > 3) giveUp();
    const a = area(c, 0);
    let row = Math.trunc(num(c, 1));
    let column = Math.trunc(num(c, 2));
    if (c.args.length < 3) {
      if (height(a) === 1) [row, column] = [1, row];
      else if (width(a) === 1) column = 1;
    }
    if (row < 0 || column < 0 || row > height(a) || column > width(a)) fail('#REF!');
    return new Area(
      a.sheet,
      row ? a.top + row - 1 : a.top,
      column ? a.left + column - 1 : a.left,
      row ? a.top + row - 1 : a.bottom,
      column ? a.left + column - 1 : a.right
    );
  },
  VLOOKUP: (c) => lookup(c, true),
  HLOOKUP: (c) => lookup(c, false)
};
// With no numbers MIN and MAX are 0.
for (const name of ['MIN', 'MAX']) {
  const plain = FUNCTIONS[name]!;
  FUNCTIONS[name] = (c) => {
    const n = plain(c) as number;
    return Number.isFinite(n) ? n : 0;
  };
}

// Reading a formula -----------------------------------------------------------

const operators: Record<string, (a: Value, b: Value) => Value> = {
  '+': (a, b) => finite(number(a) + number(b)),
  '-': (a, b) => finite(number(a) - number(b)),
  '*': (a, b) => finite(number(a) * number(b)),
  '/': (a, b) => {
    const [x, y] = [number(a), number(b)];
    return y === 0 ? fail('#DIV/0!') : finite(x / y);
  },
  '^': (a, b) => finite(number(a) ** number(b)),
  '&': (a, b) => text(a) + text(b),
  '=': (a, b) => compare(a, b) === 0,
  '<>': (a, b) => compare(a, b) !== 0,
  '<': (a, b) => compare(a, b) < 0,
  '>': (a, b) => compare(a, b) > 0,
  '<=': (a, b) => compare(a, b) <= 0,
  '>=': (a, b) => compare(a, b) >= 0
};
/** From what binds least to what binds most */
const LEVELS = [['=', '<>', '<', '>', '<=', '>='], ['&'], ['+', '-'], ['*', '/'], ['^']];

function reference(token: RefToken): Node {
  if (token.external || token.lastSheet) giveUp();
  const { sheet, from, to = from } = token;
  return ({ at, cells }) => {
    if (!cells.size(sheet)) fail('#REF!');
    const row = (end: typeof from) =>
      end.row === undefined ? null : end.row + (end.rowFixed ? 0 : at.down);
    const column = (end: typeof from) =>
      end.column === undefined ? null : end.column + (end.columnFixed ? 0 : at.right);
    const [r1, r2] = [row(from) ?? 0, row(to) ?? MAX_ROW];
    const [c1, c2] = [column(from) ?? 0, column(to) ?? MAX_COL];
    if (Math.min(r1, r2, c1, c2) < 0 || Math.max(r1, r2) > MAX_ROW || Math.max(c1, c2) > MAX_COL)
      giveUp();
    return new Area(sheet, Math.min(r1, r2), Math.min(c1, c2), Math.max(r1, r2), Math.max(c1, c2));
  };
}

function parse(formula: string): Node {
  const source = displayFormula(formula).replace(/^=/, '');
  const refs = tokenize(source).filter((t) => t.kind !== 'text');
  const all = (lex(source) ?? giveUp()).filter((l) => l.kind !== 'space');
  let at = 0;
  let word = 0;
  const is = (t: string) => all[at]?.kind === 'operator' && all[at]!.text === t;
  const take = (t: string) => is(t) && Boolean(++at);

  const operand = (): Node => {
    const next = all[at++] ?? giveUp();
    if (next.kind === 'value') {
      const t = next.text;
      if (t[0] === '"') {
        const string = t.slice(1, -1).replace(/""/g, '"');
        return () => string;
      }
      if (/^[\d.]/.test(t)) return () => Number(t);
      return () => fail(t.toUpperCase());
    }
    if (next.kind === 'operator') {
      if (next.text !== '(') giveUp();
      const inner = level(0);
      return take(')') ? inner : giveUp();
    }
    // [@Price] and the like have no token of their own here.
    const token = refs[word]?.text === next.text ? refs[word++]! : giveUp();
    if (token.kind === 'ref') return reference(token);
    if (token.kind === 'function') {
      const call = FUNCTIONS[token.text.toUpperCase()];
      if (!call || !Object.hasOwn(FUNCTIONS, token.text.toUpperCase())) giveUp();
      take('(');
      const args: (Node | null)[] = [];
      if (!take(')'))
        do args.push(is(',') || is(')') ? null : level(0));
        while (take(',') || (!take(')') && giveUp()));
      return (run) => call!({ run, args });
    }
    if (token.kind === 'table') {
      const column = /\[([^[\]#@']+)\]$/.exec(token.text)?.[1] ?? giveUp();
      return ({ cells }) => {
        const found = cells.column(token.table, column) ?? giveUp();
        const { startRow, startColumn, endRow, endColumn } = found.range;
        return new Area(found.sheet, startRow, startColumn, endRow, endColumn);
      };
    }
    if (token.kind !== 'name') return giveUp();
    if (/^(true|false)$/i.test(token.text)) {
      const yes = /^true$/i.test(token.text);
      return () => yes;
    }
    const { text: name } = token;
    return (run) => {
      const meaning = run.cells.name(name);
      if (meaning === undefined || run.depth > 8) return giveUp();
      const node = parsed(meaning) ?? giveUp();
      // A name's cells don't move with the rule.
      const place = { ...run.at, down: 0, right: 0 };
      if (tokenize(meaning).some((t) => t.kind === 'ref' && !isFixed(t))) giveUp();
      const inner = { ...run, at: place, depth: run.depth + 1 };
      const v = node(inner);
      run.left = inner.left;
      return v;
    };
  };
  const signed = (): Node => {
    if (take('+')) return signed();
    if (take('-')) {
      const inner = signed();
      return (run) => -number(scalar(run, inner(run)));
    }
    if (is('@')) giveUp();
    let node = operand();
    while (take('%')) {
      const inner = node;
      node = (run) => number(scalar(run, inner(run))) / 100;
    }
    return node;
  };
  const level = (n: number): Node => {
    const names = LEVELS[n];
    if (!names) return signed();
    let node = level(n + 1);
    for (let name; (name = names.find((o) => is(o))); ) {
      at++;
      const [a, b, how] = [node, level(n + 1), operators[name]!];
      node = (run) => how(scalar(run, a(run)), scalar(run, b(run)));
    }
    return node;
  };
  const node = level(0);
  return at === all.length ? node : giveUp();
}

const isFixed = ({ from, to = from }: RefToken) =>
  [from, to].every(
    (end) => (end.row === undefined || end.rowFixed) && (end.column === undefined || end.columnFixed)
  );

const known = new Map<string, Node | null>();
function parsed(formula: string): Node | null {
  let node = known.get(formula);
  if (node === undefined) {
    try {
      node = parse(formula);
    } catch (error) {
      if (error !== UNKNOWN) throw error;
      node = null;
    }
    if (known.size > 2000) known.clear();
    known.set(formula, node);
  }
  return node;
}

/** A formula's value, or undefined when only the full calculation knows. */
export function quickValue(formula: string, cells: Cells, at: Place): Value | undefined {
  const node = parsed(formula);
  if (!node) return undefined;
  const run: Run = { cells, at, left: MAX_READS, depth: 0 };
  try {
    return scalar(run, node(run));
  } catch (error) {
    if (error === UNKNOWN) return undefined;
    if (error instanceof FormulaError) return error;
    throw error;
  }
}
