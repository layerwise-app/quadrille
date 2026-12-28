import { describe, expect, it } from 'vitest';
import { renameSheetInFormula } from '~/xlsx/refs';
import { blockedReason } from '~/xlsx/structure';
import { RESOURCE } from '~/xlsx/types';
import { after, cellsIn, differentParts, file, open, problems, sample, sheetNamed, text, write } from './helpers/package';

const all: [string, Uint8Array, string][] = [
  ['workshop', file('workshop'), 'Jobs'],
  ['prefixed', file('prefixed'), 'Loans'],
  ['pivot', file('pivot'), 'Rentals'],
  ['Rental quote', sample('Rental quote'), 'Quote'],
  ['Stock count', sample('Stock count'), 'Count'],
  ['Season budget', sample('Season budget'), 'Budget'],
  ['Crew schedule', sample('Crew schedule'), '']
];

describe('a downloaded file', () => {
  it.each(all)('%s is the same file when nothing changed', (_, bytes) => {
    expect(problems(bytes)).toEqual([]);
    const { bytes: out, changes } = write(bytes, open(bytes).snapshot);
    expect(changes).toEqual([]);
    expect(differentParts(bytes, out)).toEqual([]);
  });

  it.each(all)('%s has only the changed cell in it', (_, bytes, name) => {
    const opened = open(bytes);
    const sheet = name ? sheetNamed(opened, name) : opened.snapshot.sheets[opened.snapshot.sheetOrder[0]!]!;
    (sheet.cellData[1] ??= {})[1] = { ...sheet.cellData[1]?.[1], v: 'Changed here', t: 1, p: undefined, f: undefined, si: undefined };
    const { bytes: out, changes } = write(bytes, opened.snapshot);
    expect(changes).toHaveLength(1);
    expect(problems(out)).toEqual([]);
    const [was, is] = [cellsIn(bytes), cellsIn(out)];
    const different = [...new Set([...was.keys(), ...is.keys()])].filter(
      (key) => was.get(key)?.split('|')[0] !== is.get(key)?.split('|')[0] || (!is.get(key)?.startsWith('=') && was.get(key) !== is.get(key))
    );
    expect(different).toEqual([`${sheet.name}!B2`]);
    // Text may be a new shared string, and Excel is told to recalculate.
    for (const part of differentParts(bytes, out))
      expect(part).toMatch(/^xl\/(worksheets\/sheet\d*|sharedStrings|workbook|calcChain|styles)\.xml$|^xl\/_rels\/workbook\.xml\.rels$|^\[Content_Types\]\.xml$/);
  });

  it('keeps charts, pictures, custom XML, print settings, and unknown extensions', () => {
    const bytes = file('workshop');
    const opened = open(bytes);
    sheetNamed(opened, 'Rates 2026').cellData[1]![1]!.v = 105;
    const { bytes: out } = write(bytes, opened.snapshot);
    const changed = differentParts(bytes, out);
    for (const part of ['xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'xl/media/image1.png', 'customXml/item1.xml', 'xl/theme/theme1.xml'])
      expect(changed).not.toContain(part);
    expect(text(out, 'xl/worksheets/sheet1.xml')).toMatch(/<pageSetup [^>]*orientation="landscape"/);
    expect(text(out, 'xl/worksheets/sheet2.xml')).toContain('<q:kept>1</q:kept>');
    expect(text(out, 'xl/workbook.xml')).toMatch(/fullCalcOnLoad="1"/);
  });

  it('writes a table filter, reads it back, and can drop it again', () => {
    const bytes = sample('Stock count');
    const set = (list: unknown[], hidden: number[]) => {
      const { snapshot } = open(bytes);
      const id = snapshot.sheetOrder[0]!;
      const entry = snapshot.resources!.find((r) => r.name === RESOURCE.tables)!;
      const tables = JSON.parse(entry.data);
      tables[id].tables[0].filters = { tableColumnFilterList: list };
      tables[id].tableFilteredOutRows = hidden;
      entry.data = JSON.stringify(tables);
      return snapshot;
    };
    const { bytes: out, changes } = write(bytes, set([null, null, { filterType: 'manual', values: ['Lamp', 'A & B'] }], [4, 5]));
    expect(changes.map((c) => c.after)).toEqual(['Table filtered']);
    expect(problems(out)).toEqual([]);
    expect(text(out, 'xl/tables/table1.xml')).toContain('<filterColumn colId="2"><filters><filter val="Lamp"/><filter val="A &amp; B"/></filters></filterColumn>');
    expect(text(out, 'xl/worksheets/sheet1.xml').match(/ hidden="1"/g)).toHaveLength(2);

    const again = open(out);
    expect(differentParts(out, write(out, again.snapshot).bytes)).toEqual([]);
    const entry = again.snapshot.resources!.find((r) => r.name === RESOURCE.tables)!;
    const tables = JSON.parse(entry.data);
    const own = tables[again.snapshot.sheetOrder[0]!];
    expect(own.tableFilteredOutRows).toEqual([4, 5]);
    own.tables[0].filters = { tableColumnFilterList: [] };
    own.tableFilteredOutRows = [];
    entry.data = JSON.stringify(tables);
    const cleared = write(out, again.snapshot).bytes;
    expect(text(cleared, 'xl/tables/table1.xml')).not.toContain('filterColumn');
    expect(text(cleared, 'xl/worksheets/sheet1.xml')).not.toContain(' hidden="1"');

    const number = { filterType: 'condition', filterInfo: { conditionType: 'number', compareType: 'between', expectedValue: [5, 10] } };
    const words = { filterType: 'condition', filterInfo: { conditionType: 'string', compareType: 'contains', expectedValue: 'LED*' } };
    const days = { filterType: 'condition', filterInfo: { conditionType: 'date', compareType: 'thisMonth' } };
    const { bytes: rules } = write(bytes, set([null, words, null, null, number, null, null, days], Array.from({ length: 339 }, (_, i) => i + 5)));
    const table = text(rules, 'xl/tables/table1.xml');
    expect(problems(rules)).toEqual([]);
    expect(table).toContain('<customFilter val="*LED~**"/>');
    expect(table).toContain('<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="5"/><customFilter operator="lessThanOrEqual" val="10"/></customFilters>');
    expect(table).toMatch(/<filterColumn colId="7"><filters><dateGroupItem year="2026" month="\d+" day="\d+" dateTimeGrouping="day"\/><\/filters>/);
  });

  it('moves a chart, notes, and references when a row is added above', () => {
    const bytes = file('workshop');
    const sheet = sheetNamed(open(bytes), 'Jobs').id;
    const op = { type: 'insert', axis: 'row', sheet, at: 1, count: 1 } as const;
    const { bytes: out } = write(bytes, after(bytes, op).snapshot, { ops: [op] });
    expect(problems(out)).toEqual([]);
    expect(text(out, 'xl/charts/chart1.xml')).toContain('Jobs!$D$5:$D$10');
    expect(text(out, 'xl/charts/chart1.xml')).toContain("'Rates 2026'!$B$2:$B$7");
    const cells = cellsIn(out);
    expect(cells.get('Jobs!E12')).toMatch(/^=SUM\(E5:E10\)\|/);
    expect(cells.get('Jobs!E5')).toContain("'Rates 2026'!$B$2");
    const opened = open(out);
    expect(opened.report.charts[0]!.from.row).toBe(open(bytes).report.charts[0]!.from.row + 1);
    expect(opened.report.notes[0]!.place).toMatchObject({ row: 5, column: 1 });
    expect(opened.report.tables[0]!.place).toMatchObject({ row: 3 });
    expect(text(out, 'xl/workbook.xml')).toContain('Jobs!$A$1:$E$13');
  });

  it('follows a renamed sheet into formulas, names, and charts', () => {
    const bytes = file('workshop');
    const opened = open(bytes);
    const rates = sheetNamed(opened, 'Rates 2026');
    for (const sheet of Object.values(opened.snapshot.sheets))
      for (const row of Object.values(sheet.cellData))
        for (const cell of Object.values(row))
          if (cell?.f) cell.f = renameSheetInFormula(cell.f, 'Rates 2026', 'Rates');
    rates.name = 'Rates';
    const names = opened.snapshot.resources!.find((r) => r.name === RESOURCE.names)!;
    names.data = names.data.replaceAll("'Rates 2026'!", 'Rates!');
    const { bytes: out, changes } = write(bytes, opened.snapshot);
    expect(problems(out)).toEqual([]);
    expect(changes).toHaveLength(1);
    for (const part of ['xl/workbook.xml', 'xl/charts/chart1.xml', 'xl/worksheets/sheet1.xml'])
      expect(text(out, part)).not.toContain('Rates 2026');
    expect(text(out, 'xl/charts/chart1.xml')).toContain('Rates!$B$2:$B$7');
    expect(cellsIn(out).get('Jobs!E4')).toContain('Rates!$B$2');
  });

  it('closes the gap when a column is deleted', () => {
    const bytes = file('workshop');
    const sheet = sheetNamed(open(bytes), 'Jobs').id;
    const op = { type: 'remove', axis: 'column', sheet, at: 1, count: 1 } as const;
    const { bytes: out } = write(bytes, after(bytes, op).snapshot, { ops: [op] });
    expect(problems(out)).toEqual([]);
    const cells = cellsIn(out);
    expect(cells.get('Jobs!D11')).toMatch(/^=SUM\(D4:D9\)\|/);
    expect(text(out, 'xl/charts/chart1.xml')).toContain('Jobs!$C$4:$C$9');
    expect(text(out, 'xl/tables/table1.xml')).toContain('ref="A3:D9"');
    expect(text(out, 'xl/tables/table1.xml')).not.toContain('name="What"');
    expect(open(out).report.charts).toHaveLength(1);
  });

  it('stops what would break a pivot table, and says why', () => {
    const { report, snapshot } = open(file('pivot'));
    const [data, view] = snapshot.sheetOrder;
    const why = (sheet: string, axis: 'row' | 'column', at: number) =>
      blockedReason({ type: 'remove', axis, sheet, at, count: 1 }, report.pivots, [], snapshot.sheets[sheet]!.name);
    expect(why(view!, 'row', 3)).toMatch(/pivot table “Fees by client”/);
    expect(why(data!, 'column', 1)).toMatch(/pivot table/);
    expect(why(view!, 'row', 20)).toBeNull();
    expect(blockedReason({ type: 'removeSheet', sheet: data! }, report.pivots, [], 'Rentals')).toMatch(/reads its data/);
  });

  it('gets the last value of functions that only run here', () => {
    const bytes = file('workshop');
    const opened = open(bytes);
    const row = sheetNamed(opened, 'Jobs').cellData[3]!;
    row[5] = { f: '=TIERPRICE(D4,A1:B2)', v: 42, t: 2 };
    const { bytes: out, valuesOnly } = write(bytes, opened.snapshot, { customFunctions: ['TIERPRICE'] });
    expect(valuesOnly).toBe(1);
    expect(cellsIn(out).get('Jobs!F4')).toBe('|42');
  });

  it('reads files with a namespace prefix and a sheet part without a number', () => {
    const opened = open(file('prefixed'));
    expect(sheetNamed(opened, 'Loans').cellData[1]![0]).toMatchObject({ v: 'Fog machine' });
    expect(opened.report.sheets[0]).toMatchObject({ formulas: 1 });
  });
});
