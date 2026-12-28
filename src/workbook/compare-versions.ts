import { cellFormula, plainValue, sharedMasters } from '~/xlsx/cells';
import { showFormula, showValue } from '~/xlsx/display';
import { cellName, mapIndex, type StructuralOp } from '~/xlsx/refs';
import { cellStyle } from '~/xlsx/cells';
import type { Sheet, Snapshot } from '~/xlsx/types';
import type { WorkbookDoc } from './doc';

export type VersionChange = {
  sheetId: string;
  sheetName: string;
  /** Empty for a sheet that was added, removed, or renamed */
  ref: string;
  row: number;
  column: number;
  before: string;
  after: string;
};

const LIMIT = 2000;

/** Row and column changes made after the earlier version, when it's known. */
function laterOps(from: WorkbookDoc, to: WorkbookDoc): StructuralOp[] {
  const shared = from.ops.every(
    (op, i) => JSON.stringify(op) === JSON.stringify(to.ops[i])
  );
  return shared ? to.ops.slice(from.ops.length) : [];
}

function texts(sheet: Sheet, snapshot: Snapshot) {
  const masters = sharedMasters(sheet);
  return (row: number, column: number): string => {
    const cell = sheet.cellData[row]?.[column];
    if (!cell) return '';
    const formula = cellFormula(cell, row, column, masters);
    return formula
      ? showFormula(formula)
      : showValue(plainValue(cell), cellStyle(cell, snapshot));
  };
}

/** What changed in the cells from 1 version to another. */
export function compareVersions(
  from: WorkbookDoc,
  to: WorkbookDoc
): { changes: VersionChange[]; more: boolean } {
  const changes: VersionChange[] = [];
  const ops = laterOps(from, to);
  const add = (change: VersionChange) => changes.push(change);
  const whole = (sheet: Sheet, before: string, after: string) =>
    add({
      sheetId: sheet.id,
      sheetName: sheet.name,
      ref: '',
      row: 0,
      column: 0,
      before,
      after
    });

  for (const id of from.snapshot.sheetOrder) {
    const sheet = from.snapshot.sheets[id]!;
    if (!to.snapshot.sheets[id]) whole(sheet, `Sheet “${sheet.name}”`, '');
  }
  for (const id of to.snapshot.sheetOrder) {
    const now = to.snapshot.sheets[id]!;
    const old = from.snapshot.sheets[id];
    if (!old) {
      whole(now, '', `Sheet “${now.name}”`);
      continue;
    }
    if (old.name !== now.name) whole(now, old.name, now.name);
    const mine = ops.filter((op) => op.sheet === id);
    const place = (index: number, axis: 'row' | 'column') => {
      let at: number | null = index;
      for (const op of mine)
        if (op.axis === axis && at !== null) at = mapIndex(at, op);
      return at;
    };
    const columns = new Map<number, number | null>();
    const textNow = texts(now, to.snapshot);
    const textOld = texts(old, from.snapshot);
    // Where each earlier cell is now, then every cell of today once.
    const before = new Map<string, string>();
    const gone: VersionChange[] = [];
    for (const [r, row] of Object.entries(old.cellData)) {
      const y = place(Number(r), 'row');
      for (const c of Object.keys(row)) {
        const text = textOld(Number(r), Number(c));
        if (!text) continue;
        if (!columns.has(Number(c)))
          columns.set(Number(c), place(Number(c), 'column'));
        const x = columns.get(Number(c));
        if (y === null || x == null) {
          if (gone.length < LIMIT)
            gone.push({
              sheetId: id,
              sheetName: now.name,
              ref: cellName(Number(r), Number(c)),
              row: Number(r),
              column: Number(c),
              before: text,
              after: ''
            });
        } else before.set(`${y}:${x}`, text);
      }
    }
    const seen = (row: number, column: number) => {
      const key = `${row}:${column}`;
      const was = before.get(key) ?? '';
      before.delete(key);
      const is = textNow(row, column);
      if (was !== is && changes.length <= LIMIT)
        add({
          sheetId: id,
          sheetName: now.name,
          ref: cellName(row, column),
          row,
          column,
          before: was,
          after: is
        });
    };
    for (const [r, row] of Object.entries(now.cellData))
      for (const c of Object.keys(row)) seen(Number(r), Number(c));
    // Reading a cell takes it out of the list, which a Map allows.
    for (const key of before.keys()) {
      const [row, column] = key.split(':').map(Number);
      seen(row!, column!);
    }
    changes.push(...gone);
  }
  return { changes: changes.slice(0, LIMIT), more: changes.length > LIMIT };
}
