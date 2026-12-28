import { describe, expect, it } from 'vitest';
import { parseRange } from '~/xlsx/refs';
import {
  builtInTableStyle,
  drawnTable,
  NEW_TABLE_STYLE,
  overTable,
  tableCellLooks,
  tableLooksOf,
  type TableLooks
} from '~/xlsx/table-styles';
import { readResource, RESOURCE, writeResource, type Table, type Tables } from '~/xlsx/types';
import { OfficePackage } from '~/xlsx/package';
import homeParts from '~/samples/parts.json';
import { Zip } from '~/xlsx/zip';
import { file, open, problems, sample, sheetNamed, text, write } from './helpers/package';

const OFFICE = 'FFFFFF 000000 E7E6E6 44546A 4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47 0563C1 954F72'.split(' ');
const looks = (flags: Partial<TableLooks['flags'][string]> = {}, custom: TableLooks['custom'] = {}): TableLooks => ({
  theme: OFFICE,
  custom,
  flags: { t: { firstColumn: false, lastColumn: false, rowStripes: true, columnStripes: false, ...flags } }
});
const draw = (style: string, all: TableLooks, ref = 'B2:D6', totals = false, hidden: number[] = []) =>
  tableCellLooks(
    drawnTable({ id: 't', range: parseRange(ref), options: { showHeader: true, showFooter: totals, tableStyleId: style } }, all, {
      isRowShown: (row) => !hidden.includes(row),
      isColumnShown: () => true
    })!
  );

describe('Excel’s table styles', () => {
  it('has all 60 and no more', () => {
    for (const [group, count] of [['Light', 21], ['Medium', 28], ['Dark', 11]] as const) {
      for (let n = 1; n <= count; n++) expect(builtInTableStyle(`TableStyle${group}${n}`, OFFICE)?.wholeTable).toBeTruthy();
      expect(builtInTableStyle(`TableStyle${group}${count + 1}`, OFFICE)).toBeUndefined();
    }
  });

  it('draws the header, stripes, and lines of Medium 2 in the file’s accent color', () => {
    const at = draw('TableStyleMedium2', looks());
    expect(at(1, 1)).toMatchObject({ fill: '#4472C4', cl: { rgb: '#FFFFFF' }, bl: 1 });
    expect(at(2, 1)).toMatchObject({ fill: '#DAE3F3', cl: { rgb: '#000000' } });
    expect(at(3, 1)!.fill).toBeUndefined();
    expect(at(4, 1)!.fill).toBe('#DAE3F3');
    const line = { s: 1, cl: { rgb: '#8FAADC' } };
    expect(at(1, 1)!.bd).toEqual({ t: line, l: line, b: line });
    expect(at(5, 3)!.bd).toEqual({ b: line, r: line });
    expect(at(6, 1)).toBeUndefined();
  });

  it('counts only shown rows, and closes the table under the last one', () => {
    const at = draw('TableStyleMedium2', looks(), 'B2:D6', false, [2, 5]);
    expect(at(2, 1)).toBeUndefined();
    expect(at(3, 1)!.fill).toBe('#DAE3F3');
    expect(at(4, 1)!.fill).toBeUndefined();
    expect(at(4, 1)!.bd?.b).toBeTruthy();
  });

  it('puts total row, first column, and last column over the stripes', () => {
    const at = draw('TableStyleMedium9', looks({ firstColumn: true, lastColumn: true }), 'A1:C4', true);
    expect(at(1, 0)).toMatchObject({ fill: '#4472C4', bl: 1 });
    expect(at(1, 1)).toMatchObject({ fill: '#B4C7E7' });
    expect(at(1, 2)).toMatchObject({ fill: '#4472C4', bl: 1 });
    expect(at(3, 1)).toMatchObject({ fill: '#4472C4', bl: 1 });
    // The thick line belongs to the header, between it and the first row.
    expect(at(0, 1)!.bd!.b).toEqual({ s: 13, cl: { rgb: '#FFFFFF' } });
    expect(at(2, 1)!.bd!.b).toEqual({ s: 13, cl: { rgb: '#FFFFFF' } });
  });

  it('draws stripes of columns, and none when they’re off', () => {
    const at = draw('TableStyleLight15', looks({ rowStripes: false, columnStripes: true }));
    expect([1, 2, 3].map((c) => at(3, c)!.fill)).toEqual(['#D9D9D9', undefined, '#D9D9D9']);
    expect(at(1, 1)!.fill).toBeUndefined();
    expect(draw('TableStyleLight1', looks({ rowStripes: false }))(2, 1)!.fill).toBeUndefined();
  });

  it('lets a cell’s own formatting win', () => {
    const look = draw('TableStyleMedium2', looks())(1, 1)!;
    const normal = { cl: { rgb: '#000000' } };
    expect(overTable({ cl: { rgb: '#000000' }, bg: null }, look, normal)).toMatchObject({ bg: { rgb: '#4472C4' }, cl: { rgb: '#FFFFFF' }, bl: 1 });
    const own = { cl: { rgb: '#C00000' }, bg: { rgb: '#FFFF00' }, bd: { b: { s: 8, cl: { rgb: '#C00000' } } } };
    expect(overTable(own, look, normal)).toMatchObject({ ...own, bd: { ...look.bd, ...own.bd } });
  });
});

const withTables = (bytes: Uint8Array, change: (tables: Table[]) => void) => {
  const opened = open(bytes);
  const id = opened.snapshot.sheetOrder[0]!;
  const all = readResource<Tables>(opened.snapshot, RESOURCE.tables);
  change((all[id] ??= { tables: [], tableFilteredOutRows: [] }).tables);
  writeResource(opened.snapshot, RESOURCE.tables, all);
  return write(bytes, opened.snapshot).bytes;
};
const added = (tableStyleId?: string): Table => ({
  id: 'new',
  name: 'Extra',
  range: parseRange('H3:I6'),
  options: { showHeader: true, tableStyleId },
  columns: [{ id: 'a', displayName: 'a' }, { id: 'b', displayName: 'b' }]
});

describe('table styles in files', () => {
  it('writes the style and stripes that were on screen for a new table', () => {
    for (const id of [undefined, 'table-default-0', NEW_TABLE_STYLE]) {
      const out = withTables(file('workshop'), (tables) => tables.push(added(id)));
      expect(problems(out)).toEqual([]);
      expect(text(out, 'xl/tables/table2.xml')).toContain(`<tableStyleInfo name="${NEW_TABLE_STYLE}" showFirstColumn="0" showLastColumn="0" showRowStripes="0"`);
      const again = open(out);
      const flags = Object.values(tableLooksOf(again.snapshot).flags);
      expect(flags[1]).toEqual({ firstColumn: false, lastColumn: false, rowStripes: false, columnStripes: false });
    }
  });

  it('keeps a table that has no style without one', () => {
    const out = withTables(file('workshop'), (tables) => tables.push(added('none')));
    expect(text(out, 'xl/tables/table2.xml')).toContain('<tableStyleInfo showFirstColumn="0"');
  });

  it('reads a style the file defines, and lists one it can’t find', () => {
    const pack = new OfficePackage(Zip.open(file('workshop')));
    const styles = pack.zip
      .text('xl/styles.xml')
      .replace(/<dxfs[^>]*\/>|<dxfs[\s\S]*<\/dxfs>/, '')
      .replace(
        /<tableStyles[^>]*\/>|<tableStyles[\s\S]*<\/tableStyles>/,
        '<dxfs count="2"><dxf><font><b/><color rgb="FF112233"/></font><border><top style="medium"><color theme="4"/></top><horizontal style="thin"><color rgb="FF445566"/></horizontal></border></dxf><dxf><fill><patternFill><bgColor rgb="FFEEDDCC"/></patternFill></fill></dxf></dxfs><tableStyles count="1"><tableStyle name="House style" pivot="0" count="2"><tableStyleElement type="wholeTable" dxfId="0"/><tableStyleElement type="secondRowStripe" size="2" dxfId="1"/></tableStyle></tableStyles>'
      );
    pack.zip.write('xl/styles.xml', new TextEncoder().encode(styles));
    const table = pack.zip.text('xl/tables/table1.xml');
    const named = (name: string) => {
      pack.zip.write('xl/tables/table1.xml', new TextEncoder().encode(table.replace('TableStyleMedium9', name)));
      return open(pack.zip.save());
    };
    const opened = named('House style');
    expect(opened.report.kept.join()).not.toMatch(/Table style/);
    const all = tableLooksOf(opened.snapshot);
    const jobs = sheetNamed(opened, 'Jobs');
    const [own] = readResource<Tables>(opened.snapshot, RESOURCE.tables)[jobs.id]!.tables;
    const at = tableCellLooks(drawnTable(own!, all, { isRowShown: () => true, isColumnShown: () => true })!);
    expect(at(2, 0)).toMatchObject({ bl: 1, cl: { rgb: '#112233' }, bd: { t: { s: 8 }, b: { s: 1, cl: { rgb: '#445566' } } } });
    // 1 plain row, then 2 filled ones
    expect([3, 4, 5, 6, 7].map((r) => at(r, 0)!.fill)).toEqual([undefined, '#EEDDCC', '#EEDDCC', undefined, '#EEDDCC']);
    expect(named('Gone').report.kept.map((k) => k.label)).toContain('Table style that can’t be shown (Gone)');
  });

  it('gives the samples no heavy stripes', () => {
    for (const name of ['Rental quote', 'Stock count', 'Season budget', 'Crew schedule']) {
      const zip = Zip.open(sample(name));
      for (const part of zip.names().filter((n) => /tables\//.test(n)))
        expect(zip.text(part)).toMatch(/<tableStyleInfo name="TableStyleLight1"[^>]* showRowStripes="0"/);
    }
  });

  it('lists the parts on the home page as they are in the sample', () => {
    const zip = Zip.open(sample('Season budget'));
    expect(homeParts['season-budget']).toEqual(
      zip.names().map((name) => ({ name, size: zip.bytes(name).length }))
    );
  });
});
