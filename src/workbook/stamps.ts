import { cellFormula, plainValue, sharedMasters, type SharedMasters } from '~/xlsx/cells';
import {
  contains,
  intersects,
  mapRange,
  normalizeFormula,
  refRange,
  tokenize,
  type Range,
  type StructuralOp
} from '~/xlsx/refs';
import {
  readResource,
  RESOURCE,
  type DefinedName,
  type Snapshot,
  type Tables
} from '~/xlsx/types';

/** A range that needs approval, and its stamp once somebody approved it. */
export type Stamp = {
  id: string;
  sheetId: string;
  range: Range;
  /** Who is asked; empty means anyone who can approve */
  approverId: string | null;
  approverName: string;
  requestedBy: string;
  requestedAt: number;
  stampedBy: string | null;
  stampedAt: number | null;
  /** What the range and everything it depends on said when it was stamped */
  fingerprint: string | null;
};

export type StampState = 'waiting' | 'valid' | 'outdated';

const VOLATILE = /^(TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY)$/i;

/** Finds the cells behind a formula: references, names, and tables. */
class Reader {
  private masters = new Map<string, SharedMasters>();
  private names: Map<string, string>;
  private tables = new Map<string, { sheet: string; range: Range }>();
  private sheets: Map<string, string>;

  constructor(private snapshot: Snapshot) {
    this.sheets = new Map(
      Object.values(snapshot.sheets).map((s) => [s.name.toLowerCase(), s.id])
    );
    this.names = new Map(
      Object.values(readResource<DefinedName>(snapshot, RESOURCE.names))
        .filter((n) => n?.name)
        .map((n) => [n.name.toLowerCase(), n.formulaOrRefString])
    );
    for (const [sheet, list] of Object.entries(
      readResource<Tables>(snapshot, RESOURCE.tables)
    ))
      for (const table of list.tables ?? [])
        this.tables.set(table.name.toLowerCase(), {
          sheet,
          range: table.range
        });
  }

  formula(sheetId: string, row: number, column: number): string | undefined {
    const sheet = this.snapshot.sheets[sheetId];
    if (!sheet) return undefined;
    let masters = this.masters.get(sheetId);
    if (!masters) this.masters.set(sheetId, (masters = sharedMasters(sheet)));
    return cellFormula(sheet.cellData[row]?.[column], row, column, masters);
  }

  sources(
    formula: string,
    sheetId: string,
    depth = 0
  ): { sheet: string; range: Range }[] {
    if (depth > 4) return [];
    return tokenize(formula).flatMap((token) => {
      if (token.kind === 'ref' && !token.external) {
        const sheet = token.sheet
          ? this.sheets.get(token.sheet.toLowerCase())
          : sheetId;
        return sheet ? [{ sheet, range: refRange(token) }] : [];
      }
      if (token.kind === 'table') {
        const table = this.tables.get(token.table.toLowerCase());
        return table ? [table] : [];
      }
      if (token.kind === 'name') {
        const target = this.names.get(
          token.text.slice(token.prefix.length).toLowerCase()
        );
        return target ? this.sources(target, sheetId, depth + 1) : [];
      }
      return [];
    });
  }
}

/** Finds out whether a cell's result comes from any of the given cells. */
export function dependencyCheck(
  snapshot: Snapshot,
  on: { sheetId: string; row: number; column: number }[]
): (sheetId: string, row: number, column: number) => boolean {
  const reader = new Reader(snapshot);
  const hit = (sheet: string, range: Range) =>
    on.some(
      (cell) =>
        cell.sheetId === sheet &&
        cell.row >= range.startRow &&
        cell.row <= range.endRow &&
        cell.column >= range.startColumn &&
        cell.column <= range.endColumn
    );
  return (sheetId, row, column) => {
    const queue = [
      {
        sheet: sheetId,
        range: { startRow: row, endRow: row, startColumn: column, endColumn: column }
      }
    ];
    const seen = new Set<string>();
    while (queue.length) {
      const { sheet, range } = queue.pop()!;
      if (hit(sheet, range)) return true;
      const cells = snapshot.sheets[sheet]?.cellData ?? {};
      for (const [r, line] of Object.entries(cells)) {
        if (Number(r) < range.startRow || Number(r) > range.endRow) continue;
        for (const c of Object.keys(line).map(Number)) {
          if (c < range.startColumn || c > range.endColumn) continue;
          const key = `${sheet}:${r}:${c}`;
          if (seen.has(key)) continue;
          seen.add(key);
          // Too far to follow: the new result is the safe one to show.
          if (seen.size > 20_000) return true;
          const formula = reader.formula(sheet, Number(r), c);
          if (formula) queue.push(...reader.sources(formula, sheet));
        }
      }
    }
    return false;
  };
}

/** A formula without its addresses, which move when rows are added. */
function shape(formula: string): string {
  return tokenize(normalizeFormula(formula))
    .map((t) => (t.kind === 'ref' ? '§' : t.text))
    .join('');
}

/** 53-bit hash (cyrb53); it detects changes and isn't a security measure. */
function hash(text: string, seed = 0): string {
  let a = 0xdeadbeef ^ seed;
  let b = 0x41c6ce57 ^ seed;
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    a = Math.imul(a ^ ch, 2654435761);
    b = Math.imul(b ^ ch, 1597334677);
  }
  a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909);
  b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909);
  return (4294967296 * (2097151 & b) + (a >>> 0)).toString(36);
}

const MAX_CELLS = 400_000;

/**
 * Reads a range and everything it depends on, in reading order, and turns it
 * into 1 short text. Adding a row elsewhere doesn't change it; changing any
 * input does.
 */
export function fingerprint(
  snapshot: Snapshot,
  sheetId: string,
  range: Range
): string {
  const reader = new Reader(snapshot);
  const seen = new Set<string>();
  const queue: { sheet: string; range: Range }[] = [{ sheet: sheetId, range }];
  let text = '';
  let count = 0;
  let sum = '';
  while (queue.length) {
    const next = queue.shift()!;
    const sheet = snapshot.sheets[next.sheet];
    if (!sheet) {
      text += '|missing';
      continue;
    }
    const { startRow, endRow, startColumn, endColumn } = next.range;
    const rows =
      endRow - startRow > 2000
        ? Object.keys(sheet.cellData)
            .map(Number)
            .filter((r) => r >= startRow && r <= endRow)
            .sort((a, b) => a - b)
        : Array.from({ length: endRow - startRow + 1 }, (_, i) => startRow + i);
    for (const r of rows) {
      const row = sheet.cellData[r];
      if (!row) continue;
      const columns = Object.keys(row)
        .map(Number)
        .filter((c) => c >= startColumn && c <= endColumn)
        .sort((a, b) => a - b);
      for (const c of columns) {
        const key = `${next.sheet}:${r}:${c}`;
        if (seen.has(key)) continue;
        seen.add(key);
        if (++count > MAX_CELLS) return hash(sum + text);
        const formula = reader.formula(next.sheet, r, c);
        if (formula) {
          // A volatile function changes by itself, which isn't an edit.
          text += `|f${shape(formula)}`;
          queue.push(...reader.sources(formula, next.sheet));
        } else {
          const value = plainValue(row[c]);
          if (value.type) text += `|${value.type}${value.value}`;
        }
        if (text.length > 1 << 20) {
          sum = hash(sum + text);
          text = '';
        }
      }
    }
  }
  return hash(sum + text);
}

export function stampState(stamp: Stamp, snapshot: Snapshot): StampState {
  if (!stamp.stampedAt || !stamp.fingerprint) return 'waiting';
  return fingerprint(snapshot, stamp.sheetId, stamp.range) === stamp.fingerprint
    ? 'valid'
    : 'outdated';
}

/** Moves stamps along with their cells; a stamp on removed cells goes too. */
export function moveStamps(stamps: Stamp[], op: StructuralOp): Stamp[] {
  return stamps.flatMap((stamp) => {
    if (stamp.sheetId !== op.sheet) return [stamp];
    const range = mapRange(stamp.range, op);
    return range ? [{ ...stamp, range }] : [];
  });
}

/** The stamp that locks any of these cells. A locked range can't be edited. */
export function lockedBy(
  stamps: Stamp[],
  sheetId: string,
  range: Range
): Stamp | undefined {
  return stamps.find(
    (s) => s.stampedAt && s.sheetId === sheetId && intersects(s.range, range)
  );
}

export const covers = (stamp: Stamp, sheetId: string, range: Range) =>
  stamp.sheetId === sheetId && contains(stamp.range, range);

export const isVolatileFormula = (formula: string) =>
  tokenize(formula).some(
    (t) => t.kind === 'function' && VOLATILE.test(t.text)
  );
