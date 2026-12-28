import {
  normalizeFormula,
  offsetFormula
} from './refs';
import { styleKey } from './styles';
import {
  readResource,
  RESOURCE,
  type Cell,
  type CellStyle,
  type Filter,
  type Sheet,
  type Snapshot,
  type Tables,
  type TextRun
} from './types';

export type SharedMasters = Map<
  string,
  { formula: string; row: number; column: number }
>;

/** The editor also shares formulas between filled cells, by an ID. */
export function sharedMasters(sheet: Sheet): SharedMasters {
  const masters: SharedMasters = new Map();
  for (const [r, row] of Object.entries(sheet.cellData))
    for (const c in row) {
      const cell = row[c as unknown as number];
      if (cell?.si && cell.f)
        masters.set(cell.si, {
          formula: cell.f,
          row: Number(r),
          column: Number(c)
        });
    }
  return masters;
}

export function cellFormula(
  cell: Cell | null | undefined,
  row: number,
  column: number,
  masters: SharedMasters
): string | undefined {
  if (!cell) return undefined;
  if (cell.f) return cell.f;
  const master = cell.si ? masters.get(cell.si) : undefined;
  return master
    ? offsetFormula(master.formula, row - master.row, column - master.column)
    : undefined;
}

export function cellStyle(
  cell: Cell | null | undefined,
  snapshot: Snapshot
): CellStyle | undefined {
  const s = cell?.s;
  if (!s) return undefined;
  return (typeof s === 'string' ? snapshot.styles[s] : s) ?? undefined;
}

/** Rows that a filter on the sheet or on 1 of its tables hides. */
export function filteredRows(snapshot: Snapshot, sheetId: string): Set<number> {
  const filter = readResource<Filter>(snapshot, RESOURCE.filters)[sheetId];
  const tables = readResource<Tables>(snapshot, RESOURCE.tables)[sheetId];
  return new Set([
    ...(filter?.cachedFilteredOut ?? []),
    ...(tables?.tableFilteredOutRows ?? [])
  ]);
}

export type Plain = { type: 'n' | 's' | 'b' | ''; value: string | number };

const EMPTY: Plain = { type: '', value: '' };

/** A cell's value in 1 form, whichever way it's stored. */
export function plainValue(cell: Cell | null | undefined): Plain {
  if (!cell) return EMPTY;
  let v = cell.v;
  if (cell.p?.body)
    v = cell.p.body.dataStream.replace(/\r\n$/, '').replace(/\r/g, '\n');
  if (v === undefined || v === null || v === '') return EMPTY;
  if (cell.t === 3 || typeof v === 'boolean')
    return {
      type: 'b',
      value: v === true || v === 1 || /^(1|true)$/i.test(String(v)) ? 1 : 0
    };
  if (cell.t === 1 || cell.t === 4)
    return { type: 's', value: String(v).replace(/\r\n?/g, '\n') };
  if (typeof v === 'number') return { type: 'n', value: v };
  if (v.trim() !== '' && !Number.isNaN(Number(v)))
    return { type: 'n', value: Number(v) };
  return { type: 's', value: v.replace(/\r\n?/g, '\n') };
}

export const samePlain = (a: Plain, b: Plain) =>
  a.type === b.type &&
  (a.value === b.value ||
    (a.type === 'n' &&
      Math.abs(Number(a.value) - Number(b.value)) <=
        1e-12 * Math.abs(Number(a.value))));

export function cellLink(cell: Cell | null | undefined): string {
  const range = cell?.p?.body?.customRanges?.find(
    (r) => r.rangeType === 0 || r.rangeType === 'hyperlink'
  );
  return range?.properties?.url ?? '';
}

/** Text runs that differ from the cell's own look. */
export function cellRuns(cell: Cell | null | undefined): TextRun[] {
  return (cell?.p?.body?.textRuns ?? []).filter(
    (run) => run.ed > run.st && run.ts && styleKey(run.ts).replace(/;/g, '')
  );
}

export const runsKey = (cell: Cell | null | undefined) =>
  cellRuns(cell)
    .map((r) => `${r.st}-${r.ed}:${styleKey(r.ts)}`)
    .join('/');

export const sameFormula = (
  a: string | undefined,
  b: string | undefined,
  host?: string
) =>
  a === b ||
  (a !== undefined &&
    b !== undefined &&
    normalizeFormula(a, host) === normalizeFormula(b, host));
