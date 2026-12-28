import {
  cellFormula,
  plainValue,
  sharedMasters,
  type Plain,
  type SharedMasters
} from '~/xlsx/cells';
import { showFormula, showValue } from '~/xlsx/display';
import { refRange, tokenize } from '~/xlsx/refs';
import type { Cell, Snapshot } from '~/xlsx/types';
import type { Difference } from '~/workbook/doc';

export type CheckInput = {
  /** The workbook with the values Excel saved */
  snapshot: Snapshot;
  /** What the same formulas give here, by sheet, row, and column */
  results: Record<string, Record<number, Record<number, Cell | null>>>;
  /** Whether somebody already edited what a formula reads */
  isEdited?: (sheetId: string, row: number, column: number) => boolean;
};

const CHANGES_BY_ITSELF = /^(TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY)$/i;

function sameResult(saved: Plain, here: Plain): boolean {
  if (saved.type === here.type) {
    if (saved.type !== 'n') return saved.value === here.value;
    const a = Number(saved.value);
    const b = Number(here.value);
    return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a));
  }
  // An empty result and "" look the same to people and to formulas.
  if (saved.type === '' || here.type === '')
    return (
      (saved.value === '' || saved.value === 0) &&
      (here.value === '' || here.value === 0)
    );
  return false;
}

/**
 * Finds formulas whose result isn't the one Excel saved. Results that change
 * by themselves, such as TODAY(), are returned apart so they can be shown, and
 * so are results that follow an edit made before this was done.
 */
export function differencesIn(
  { snapshot, results, isEdited }: CheckInput,
  customFunctions: readonly string[]
): {
  differences: Difference[];
  volatile: Record<string, Record<number, Record<number, Cell>>>;
} {
  const differences: Difference[] = [];
  const volatile: Record<string, Record<number, Record<number, Cell>>> = {};
  const masters = new Map<string, SharedMasters>();
  const byName = new Map(
    Object.values(snapshot.sheets).map((s) => [s.name.toLowerCase(), s.id])
  );
  const formulaAt = (sheetId: string, row: number, column: number) => {
    const sheet = snapshot.sheets[sheetId];
    if (!sheet) return undefined;
    let shared = masters.get(sheetId);
    if (!shared) masters.set(sheetId, (shared = sharedMasters(sheet)));
    return cellFormula(sheet.cellData[row]?.[column], row, column, shared);
  };
  const memo = new Map<string, boolean>();
  const custom = new Set(customFunctions);

  /** Whether a result depends on today's date, chance, or our own functions. */
  const movesByItself = (sheetId: string, row: number, column: number) => {
    const stack = [{ sheetId, row, column }];
    const seen = new Set<string>();
    while (stack.length) {
      const at = stack.pop()!;
      const key = `${at.sheetId}:${at.row}:${at.column}`;
      if (seen.has(key)) continue;
      seen.add(key);
      if (memo.get(key)) return true;
      if (seen.size > 20_000) return false;
      const formula = formulaAt(at.sheetId, at.row, at.column);
      if (!formula) continue;
      for (const token of tokenize(formula)) {
        if (
          token.kind === 'function' &&
          (CHANGES_BY_ITSELF.test(token.text) ||
            custom.has(token.text.toUpperCase()))
        )
          return true;
        if (token.kind !== 'ref' || token.external) continue;
        const target = token.sheet
          ? byName.get(token.sheet.toLowerCase())
          : at.sheetId;
        const sheet = target && snapshot.sheets[target];
        if (!sheet) continue;
        const range = refRange(token);
        for (
          let r = range.startRow;
          r <= Math.min(range.endRow, sheet.rowCount);
          r++
        ) {
          const cells = sheet.cellData[r];
          if (!cells) continue;
          for (const c of Object.keys(cells)) {
            const n = Number(c);
            if (n < range.startColumn || n > range.endColumn) continue;
            if (cells[n]?.f || cells[n]?.si)
              stack.push({ sheetId: target, row: r, column: n });
          }
        }
      }
    }
    return false;
  };

  for (const [sheetId, rows] of Object.entries(results))
    for (const [r, row] of Object.entries(rows))
      for (const [c, result] of Object.entries(row)) {
        const at = { row: Number(r), column: Number(c) };
        const cell = snapshot.sheets[sheetId]?.cellData[at.row]?.[at.column];
        const formula = formulaAt(sheetId, at.row, at.column);
        if (!formula) continue;
        const saved = plainValue(cell);
        const here = plainValue(result);
        if (sameResult(saved, here)) continue;
        // A file made by a program often has formulas without results.
        const neverSaved = saved.type === '';
        const moves =
          !neverSaved && movesByItself(sheetId, at.row, at.column);
        if (neverSaved || moves || isEdited?.(sheetId, at.row, at.column)) {
          if (moves) memo.set(`${sheetId}:${at.row}:${at.column}`, true);
          ((volatile[sheetId] ??= {})[at.row] ??= {})[at.column] = {
            v: result?.v,
            t: result?.t
          };
          continue;
        }
        differences.push({
          sheetId,
          ...at,
          formula: showFormula(formula),
          saved: showValue(saved),
          here: showValue(here) || '(empty)'
        });
      }
  return { differences, volatile };
}
