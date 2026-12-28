import { describe, expect, it } from 'vitest';
import {
  allowedSheetName,
  cellProblem,
  factsOf,
  looksLikeCell,
  mergeProblem,
  nameProblem,
  problemsIn,
  ruleProblems,
  sheetNameProblem,
  validationProblem
} from '~/xlsx/excel-rules';
import { formulaProblem } from '~/xlsx/formula-check';
import { parseRange } from '~/xlsx/refs';
import {
  readResource,
  RESOURCE,
  writeResource,
  type DefinedName,
  type DvRule,
  type Snapshot,
  type Table,
  type Tables
} from '~/xlsx/types';
import { cellsIn, file, open, problems, sheetNamed, text, write } from './helpers/package';

const bytes = file('workshop');

/** Changes the workshop file as the editor never would, and writes it. */
function forced(change: (snapshot: Snapshot, jobs: Snapshot['sheets'][string]) => void) {
  const opened = open(bytes);
  change(opened.snapshot, sheetNamed(opened, 'Jobs'));
  const found = problemsIn(factsOf(opened.snapshot)).map((p) => p.message);
  const { bytes: out, changes } = write(bytes, opened.snapshot);
  expect(problems(out)).toEqual([]);
  // What was written opens here again too, with nothing left to complain about.
  expect(problemsIn(factsOf(open(out).snapshot))).toEqual([]);
  return { found, out, changes, notes: changes.map((c) => c.after).join('\n') };
}

const table = (name: string, ref: string, columns: string[]): Table => ({
  id: name,
  name,
  range: parseRange(ref),
  options: { showHeader: true, showAutoFilter: true },
  columns: columns.map((displayName, i) => ({ id: `c${i}`, displayName }))
});

function editTables(snapshot: Snapshot, sheetId: string, change: (tables: Table[]) => void) {
  const all = readResource<Tables>(snapshot, RESOURCE.tables);
  const own = (all[sheetId] ??= { tables: [], tableFilteredOutRows: [] });
  change(own.tables);
  writeResource(snapshot, RESOURCE.tables, all);
}

describe('what Excel would repair never gets into the file', () => {
  it('starts from a file with nothing wrong', () => {
    expect(forced(() => {}).found).toEqual([]);
  });

  it('merged cells in a table', () => {
    const { found, out, notes } = forced((_, jobs) => jobs.mergeData!.push(parseRange('D5:E6')));
    expect(found.join()).toMatch(/merged cells in a table/);
    expect(text(out, 'xl/worksheets/sheet1.xml')).not.toContain('D5:E6');
    expect(notes).toMatch(/Left out of the file/);
  });

  it('merged cells that overlap', () => {
    const ranges = [parseRange('H2:I3'), parseRange('I3:J4')];
    expect(mergeProblem(ranges)!.message).toMatch(/merged already/);
    expect(mergeProblem([parseRange('H2:I3'), parseRange('H4:I4')])).toBeNull();
    const { out } = forced((_, jobs) => jobs.mergeData!.push(...ranges));
    expect(text(out, 'xl/worksheets/sheet1.xml')).toContain('ref="H2:I3"');
    expect(text(out, 'xl/worksheets/sheet1.xml')).not.toContain('I3:J4');
  });

  it('a table over merged cells', () => {
    const opened = open(bytes);
    sheetNamed(opened, 'Jobs').mergeData!.push(parseRange('H14:I14'));
    const merged = write(bytes, opened.snapshot).bytes;
    const again = open(merged);
    const jobs = sheetNamed(again, 'Jobs');
    editTables(again.snapshot, jobs.id, (list) => list.push(table('Extra', 'H13:I16', ['a', 'b'])));
    expect(problemsIn(factsOf(again.snapshot))).toHaveLength(1);
    const { bytes: out, changes } = write(merged, again.snapshot);
    expect(problems(out)).toEqual([]);
    expect(changes.at(-1)!.after).toMatch(/merged cells/);
  });

  it('tables that overlap, and one that grew over another', () => {
    const { found, out } = forced((snapshot, { id }) =>
      editTables(snapshot, id, (list) => list.push(table('Second', 'E8:G12', ['x', 'y', 'z'])))
    );
    expect(found.join()).toMatch(/on top of another/);
    expect(() => text(out, 'xl/tables/table2.xml')).toThrow();
    const grown = forced((snapshot, { id }) =>
      editTables(snapshot, id, (list) => {
        list.push(table('Second', 'H3:I6', ['x', 'y']));
        list[1]!.range.startColumn = 4;
      })
    );
    expect(grown.found).not.toEqual([]);
  });

  it('empty and repeated headings', () => {
    const { found, out } = forced((_, jobs) => {
      jobs.cellData[2]![1] = { v: 'job', t: 1 };
      jobs.cellData[2]![2] = { v: 'Hours', t: 1 };
    });
    expect(found.join()).toMatch(/different heading/);
    const names = [...text(out, 'xl/tables/table1.xml').matchAll(/tableColumn id="\d+" name="([^"]*)"/g)].map((m) => m[1]!.toLowerCase());
    expect(new Set(names).size).toBe(5);
    const blank = forced((snapshot, { id }) =>
      editTables(snapshot, id, (list) => list.push(table('Blank', 'H3:I6', ['', ''])))
    );
    expect(blank.found.join()).toMatch(/H3 is empty/);
    expect(cellsIn(blank.out).get('Jobs!H3')).toBe('|Column1');
  });

  it('numbers and formulas as headings of a new table', () => {
    const { found, out } = forced((snapshot, jobs) => {
      jobs.cellData[2]![7] = { v: 2026, t: 2 };
      jobs.cellData[2]![8] = { v: 3, t: 2, f: '=1+2' };
      editTables(snapshot, jobs.id, (list) => list.push(table('Years', 'H3:I6', ['2026', '3'])));
    });
    expect(found.join()).toMatch(/I3 is a formula/);
    expect(text(out, 'xl/worksheets/sheet1.xml')).toMatch(/<c r="H3"[^>]* t="(inlineStr|s)"/);
    expect(cellsIn(out).get('Jobs!I3')).toBe('|3');
  });

  it('a table without a row of data', () => {
    const { found } = forced((snapshot, { id }) =>
      editTables(snapshot, id, (list) => list.push(table('Bare', 'H3:I3', ['x', 'y'])))
    );
    expect(found.join()).toMatch(/at least 1 row of data/);
  });

  it('table names that are taken, or look like a cell', () => {
    const { found, out } = forced((snapshot, { id }) =>
      editTables(snapshot, id, (list) =>
        list.push(table('Q1', 'H3:I6', ['x', 'y']), table('Tax', 'K3:L6', ['x', 'y']), table('jobs_TABLE', 'N3:O6', ['x', 'y']))
      )
    );
    expect(found).toHaveLength(3);
    expect(text(out, 'xl/tables/table2.xml')).toContain('displayName="Table_Q1"');
    expect(text(out, 'xl/tables/table3.xml')).toContain('displayName="Tax_2"');
  });

  it('names of cells that look like an address', () => {
    const { found, out, notes } = forced((snapshot) => {
      const names = readResource<DefinedName>(snapshot, RESOURCE.names);
      names.bad = { id: 'bad', name: 'FY26', formulaOrRefString: 'Jobs!$A$1' };
      names.good = { id: 'good', name: 'Year_26', formulaOrRefString: 'Jobs!$A$1' };
      writeResource(snapshot, RESOURCE.names, names);
    });
    expect(found.join()).toMatch(/looks like the address/);
    expect(text(out, 'xl/workbook.xml')).not.toContain('FY26');
    expect(text(out, 'xl/workbook.xml')).toContain('name="Year_26"');
    expect(notes).toMatch(/Left out/);
  });

  it('sheet names, along with the formulas that use them', () => {
    const { out } = forced((snapshot, jobs) => {
      const name = 'Rates/2027 for everyone in the workshop';
      jobs.cellData[20] = { 0: { v: 1, t: 2, f: `='${name}'!B2` } };
      snapshot.sheetOrder.push('next', 'copy');
      snapshot.sheets.next = { ...jobs, id: 'next', name, cellData: { 1: { 1: { v: 1, t: 2 } } }, mergeData: [] };
      snapshot.sheets.copy = { ...jobs, id: 'copy', name: 'JOBS', cellData: {}, mergeData: [] };
    });
    expect(text(out, 'xl/workbook.xml')).toContain('name="Rates 2027 for everyone in the"');
    expect(cellsIn(out).get('Jobs!A21')).toBe("='Rates 2027 for everyone in the'!B2|1");
    expect(text(out, 'xl/workbook.xml')).toContain('name="JOBS 2"');
  });

  it('long texts, long formulas, and formulas Excel can’t read', () => {
    const { out, notes } = forced((_, jobs) => {
      jobs.cellData[20] = {
        0: { v: 'x'.repeat(40_000), t: 1 },
        1: { v: 7, t: 2, f: `=${'1+'.repeat(4100)}1` },
        2: { v: '#NAME?', t: 1, f: '=SUM(A1' },
        3: { v: 0, t: 2, f: '=SUM()' },
        4: { v: 2, t: 2, f: '=SUM(1,1)' }
      };
    });
    const cells = cellsIn(out);
    expect(cells.get('Jobs!A21')).toHaveLength(32_767 + 1);
    expect(cells.get('Jobs!B21')).toBe('|7');
    expect(cells.get('Jobs!C21')).toBe('|#NAME?');
    expect(cells.get('Jobs!D21')).toBe('|0');
    expect(cells.get('Jobs!E21')).toBe('=SUM(1,1)|2');
    expect(notes).toMatch(/because Excel can’t read =SUM\(A1/);
  });

  it('rules, number formats, and sizes over the limit', () => {
    const { out } = forced((snapshot, jobs) => {
      const rules = readResource<DvRule[]>(snapshot, RESOURCE.validation);
      (rules[jobs.id] ??= []).push({ uid: 'long', type: 'list', formula1: 'word,'.repeat(60), ranges: [parseRange('H2')] });
      writeResource(snapshot, RESOURCE.validation, rules);
      jobs.cellData[20] = { 0: { v: 1, t: 2, s: { n: { pattern: '0;0;0;0;0;[' }, fs: 900 } } };
      jobs.columnData![7] = { w: 5000 };
      jobs.rowData![20] = { h: 900, ia: 0 };
    });
    const sheet = text(out, 'xl/worksheets/sheet1.xml');
    expect(sheet).not.toContain('word,word');
    expect(sheet).toMatch(/<col min="8" max="8"[^>]* width="255"/);
    expect(sheet).toMatch(/<row r="21"[^>]* ht="409.5"/);
    expect(text(out, 'xl/styles.xml')).toContain('<sz val="409"/>');
    expect(text(out, 'xl/styles.xml')).not.toContain('0;0;0;0;0;[');
  });
});

describe('the rules', () => {
  it('knows which names Excel takes', () => {
    for (const name of ['', 'x'.repeat(32), 'a/b', 'a\\b', 'a?', 'a*', '[a', 'a]', 'a:b', "'a", "a'", 'History', 'JOBS'])
      expect(sheetNameProblem(name, ['Jobs']), name).toBeTruthy();
    for (const name of ['x'.repeat(31), "Ana's list", 'Q1 (new)', 'Übersicht', '2026']) expect(sheetNameProblem(name, ['Jobs']), name).toBeNull();
    for (const name of ['A1', 'xfd1048576', 'FY26', 'R1C1', 'r', 'c', 'RC', 'R5', 'C12']) expect(looksLikeCell(name), name).toBe(true);
    for (const name of ['XFE1', 'A0', 'Rate', 'A1048577', 'Total1x']) expect(looksLikeCell(name), name).toBe(false);
    for (const name of ['1st', 'a b', 'a-b', 'true', 'x'.repeat(256)]) expect(nameProblem(name), name).toBeTruthy();
    for (const name of ['_x', 'Año.2', 'Jobs_table', '\\a']) expect(nameProblem(name), name).toBeNull();
    expect(allowedSheetName('a/b', ['A B'])).toBe('a b 2');
    expect(allowedSheetName('n'.repeat(40), ['n'.repeat(31)])).toBe(`${'n'.repeat(29)} 2`);
  });

  it('counts characters the way Excel does', () => {
    expect(cellProblem({ v: 'x'.repeat(32_767), t: 1 })).toBeNull();
    expect(cellProblem({ v: 'x'.repeat(32_768), t: 1 })).toMatch(/32,767/);
    const formula = (length: number) => `=${'1+'.repeat((length - 2) / 2)}1`;
    expect(formula(8192)).toHaveLength(8192);
    expect(formulaProblem(formula(8192))).toBeNull();
    expect(formulaProblem(formula(8194))).toMatch(/8,192/);
    expect(formulaProblem(`="${'x'.repeat(256)}"`)).toMatch(/255/);
  });

  it('reads every kind of formula Excel does', () => {
    for (const formula of [
      '=IF(A1,,2)', '=-A1%', '=2^-1', '=.5+1E+3', '=A1#', '=@A1', '={1,2;-3,"x"}', '=A1:B2 B1:C3', '=SUM((A1,B2))',
      "='It''s'!A1", "='a b'!#REF!", '=[1]Sheet1!A1', '=Sheet1:Sheet3!A1', '=INDEX(A1:A5,1):A5', '=1:5', '=$A:$B',
      '=Jobs_table[[#Headers],[a b]]', '=[@Price]*2', '=LAMBDA(x,x+1)(5)', '=LET(x,1,x)', '=A1&"x""y"', '=TIERPRICE(A1, B1)', '=ROW()', '=SUM(,)'
    ])
      expect(formulaProblem(formula), formula).toBeNull();
  });

  it('refuses what Excel can’t read', () => {
    for (const formula of ['=', '=SUM(', '=1+', '=(1', '="a', '={1,2', '=,1', '=A1:', '=1 2', '=)', '=A1+*2', '==1', '=SUM(A1))', '=SUM()', '=IF(1)', '=1,2', '=NOW(1)'])
      expect(formulaProblem(formula), formula).toBeTruthy();
    expect(formulaProblem('=IF(1)')).toMatch(/^IF has too few/);
  });

  it('checks rules for cells', () => {
    const rule: DvRule = { uid: '1', type: 'list', formula1: 'a,b', ranges: [parseRange('A1')] };
    expect(validationProblem(rule)).toBeNull();
    expect(validationProblem({ ...rule, formula1: 'x'.repeat(256) })).toMatch(/255/);
    expect(validationProblem({ ...rule, errorTitle: 'x'.repeat(33) })).toMatch(/32/);
    const format = (value: string) => ({ cfId: '1', ranges: [], stopIfTrue: false, rule: { type: 'highlightCell', subType: 'formula', value } });
    expect(ruleProblems({}, { a: [format('=A1>')] })).toHaveLength(1);
    expect(ruleProblems({}, { a: [format('=A1>1')] })).toEqual([]);
  });
});
