import { readFileSync, readdirSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { FormulaError, quickValue, type Cells, type Value } from '~/xlsx/quick-formula';
import { readResource, RESOURCE, type Cell, type Snapshot } from '~/xlsx/types';
import { open } from './helpers/package';

const valueOf = (cell: Cell | null | undefined): Value => {
  const v = cell?.v ?? null;
  if (cell?.t === 3) return v === true || v === 1;
  return typeof v === 'string' && /^#[A-Z/0]+[!?A]$/.test(v) ? new FormulaError(v) : v;
};

function cellsOf(snapshot: Snapshot, own: string): Cells {
  const sheetOf = (name: string | undefined) =>
    name === undefined
      ? snapshot.sheets[own]
      : Object.values(snapshot.sheets).find((s) => s.name === name);
  return {
    value: (name, row, column) => valueOf(sheetOf(name)?.cellData[row]?.[column]),
    size: (name) => {
      const sheet = sheetOf(name);
      return sheet ? { rows: sheet.rowCount, columns: sheet.columnCount } : null;
    },
    name: () => undefined,
    column: () => undefined
  };
}

const grid: Value[][] = [
  ['Grain', 5, true, null],
  ['Fruit', 0.1, false, new FormulaError('#N/A')],
  ['grain', 12, null, ''],
  ['Straße', -3, '7', 46000]
];
const cells: Cells = {
  value: (_, row, column) => grid[row]?.[column] ?? null,
  size: (sheet) => (sheet === 'Gone' ? null : { rows: 20, columns: 8 }),
  name: (name) => ({ Limit: '=$B$3', Loose: '=B3' })[name],
  column: (table, column) =>
    table === 'Items' && column === 'Amount'
      ? {
          sheet: 'Data',
          range: { startRow: 0, endRow: 3, startColumn: 1, endColumn: 1 }
        }
      : undefined
};
const at = (formula: string, down = 0, right = 0) =>
  quickValue(formula, cells, { row: 0, column: 0, down, right });

describe('conditional formats before the calculation', () => {
  it('gives the values Excel saved in every sample', () => {
    let checked = 0;
    const folder = 'public/samples/';
    for (const file of readdirSync(folder).filter((f) => f.endsWith('.xlsx'))) {
      const { snapshot } = open(new Uint8Array(readFileSync(folder + file)));
      for (const sheet of Object.values(snapshot.sheets))
        for (const [row, line] of Object.entries(sheet.cellData))
          for (const [column, cell] of Object.entries(line)) {
            // Today's date changes the rest.
            if (!cell?.f || /TODAY|NOW/.test(cell.f)) continue;
            const value = quickValue(cell.f, cellsOf(snapshot, sheet.id), {
              row: Number(row),
              column: Number(column),
              down: 0,
              right: 0
            });
            if (value === undefined) continue;
            checked++;
            const saved = valueOf(cell);
            const where = `${file} ${sheet.name} ${row}:${column} ${cell.f}`;
            if (typeof value === 'number' && typeof saved === 'number')
              expect(value, where).toBeCloseTo(saved, 6);
            else expect(value ?? '', where).toEqual(saved ?? '');
          }
    }
    expect(checked).toBeGreaterThan(500);
  });

  it('knows every rule with a formula in the samples', () => {
    let rules = 0;
    const folder = 'public/samples/';
    for (const file of readdirSync(folder).filter((f) => f.endsWith('.xlsx'))) {
      const { snapshot } = open(new Uint8Array(readFileSync(folder + file)));
      const all = readResource<
        { ranges: { startRow: number; startColumn: number }[]; rule: { value?: unknown } }[]
      >(snapshot, RESOURCE.conditionalFormats);
      for (const [sheet, list] of Object.entries(all ?? {}))
        for (const { ranges, rule } of list) {
          if (typeof rule.value !== 'string' || !rule.value.startsWith('=')) continue;
          rules++;
          const { startRow: row, startColumn: column } = ranges[0]!;
          expect(
            quickValue(rule.value, cellsOf(snapshot, sheet), {
              row,
              column,
              down: 1,
              right: 0
            }),
            rule.value
          ).toBeDefined();
        }
    }
    expect(rules).toBeGreaterThan(8);
  });

  it('carries relative references to each cell', () => {
    expect(at('=A1="Grain"')).toBe(true);
    expect(at('=A1="Grain"', 1)).toBe(false);
    expect(at('=A1="Grain"', 2)).toBe(true);
    expect(at('=$B$1>$B1', 1)).toBe(true);
    expect(at('=MOD(ROW(),2)=1', 1)).toBe(false);
  });

  it('compares and calculates as Excel does', () => {
    expect(at('=B2*3=0.3')).toBe(true);
    expect(at('=-2^2')).toBe(4);
    expect(at('=D1=0')).toBe(true);
    expect(at('=D1=""')).toBe(true);
    expect(at('=C4>1000')).toBe(true);
    expect(at('=1&2="12"')).toBe(true);
    expect(at('=ISERROR(D2)')).toBe(true);
    expect(at('=IF(TRUE,1,1/0)')).toBe(1);
    expect(at('=AND(B1:B4)')).toBe(true);
    expect(at('=COUNTIF(A1:A4,"gr*")')).toBe(2);
    expect(at('=COUNTIF(A:A,"Fruit")')).toBe(1);
    expect(at('=SUMIF(A1:A4,"grain",B1:B4)')).toBe(17);
    expect(at('=MAX(B1:B4)-MIN($B:$B)')).toBe(15);
    expect(at('=NOT(ISERROR(SEARCH("AIN",A1)))')).toBe(true);
    expect(at('=VLOOKUP("fruit",A1:B4,2,FALSE)')).toBe(0.1);
    expect(at('=ROUND(1.005,2)')).toBe(1.01);
    expect(at('=1/0')).toEqual(new FormulaError('#DIV/0!'));
    expect(at('=Gone!A1')).toEqual(new FormulaError('#REF!'));
  });

  it('follows names and table columns', () => {
    expect(at('=B1>Limit')).toBe(false);
    expect(at('=SUM(Items[Amount])')).toBeCloseTo(14.1);
  });

  it('leaves what it doesn’t know to the calculation', () => {
    for (const formula of [
      '=LAMBDA(x,x)(1)',
      '=INDIRECT("A1")=1',
      '=A1:A4="Grain"',
      '=Missing>1',
      '=Loose>1',
      '=SUM(Items[@Amount])',
      '="5%"*1',
      '=SUM(',
      '=constructor(1)'
    ])
      expect(at(formula), formula).toBeUndefined();
  });
});
