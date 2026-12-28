/** Values a function receives: 1 cell, or rows of cells for a range. */
export type CellValue = string | number | boolean | null;
export type Argument = CellValue | CellValue[][];

export type Context = {
  /** Today as a whole number of days, as Excel counts them */
  today: number;
  /** True while a valid stamp covers the whole range */
  isStamped: (address: string) => boolean;
};

export type FunctionArgument = {
  name: string;
  description: string;
  example: string;
  /** Pass the range's address, such as Budget!B4:G12, and not its values. */
  address?: boolean;
  optional?: boolean;
};

/**
 * A function people can type in a cell. Add a file to this folder, export 1 of
 * these as default, and list it in index.ts.
 */
export type SheetFunction = {
  /** Capital letters, as it's typed in a formula */
  name: string;
  description: string;
  arguments: FunctionArgument[];
  /** Recalculate each time the workbook opens, as TODAY() does */
  volatile?: boolean;
  /** Return a value, or throw a FormulaError for #VALUE! and friends. */
  run: (args: Argument[], context: Context) => CellValue;
};

export class FormulaError extends Error {
  constructor(readonly code: '#VALUE!' | '#N/A' | '#REF!' | '#NUM!') {
    super(code);
  }
}

/** Reads a number the way a formula does, or stops with #VALUE!. */
export function toNumber(value: Argument | undefined): number {
  const v = Array.isArray(value) ? value[0]?.[0] : value;
  const n =
    typeof v === 'string' && v.trim() === '' ? NaN : Number(v ?? NaN);
  if (!Number.isFinite(n)) throw new FormulaError('#VALUE!');
  return n;
}
