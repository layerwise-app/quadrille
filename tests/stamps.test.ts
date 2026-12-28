import { describe, expect, it } from 'vitest';
import { dependencyCheck, fingerprint, lockedBy, moveStamps, stampState, type Stamp } from '~/workbook/stamps';
import { parseRange } from '~/xlsx/refs';
import { RESOURCE, type Snapshot } from '~/xlsx/types';

const workbook = (): Snapshot =>
  ({
    id: 'w', name: 'Budget', styles: {}, sheetOrder: ['s', 'r'],
    sheets: {
      s: { id: 's', name: 'Budget', cellData: { 0: { 0: { v: 10, t: 2 }, 1: { f: '=A1*Rate', v: 20, t: 2 }, 5: { v: 'apart', t: 1 } }, 1: { 1: { f: "=SUM('Price list'!A1:A3)", v: 6, t: 2 } }, 2: { 1: { f: '=TODAY()', v: 1, t: 2 } } } },
      r: { id: 'r', name: 'Price list', cellData: { 0: { 0: { v: 1, t: 2 } }, 1: { 0: { v: 2, t: 2 } }, 2: { 0: { v: 3, t: 2 } }, 8: { 0: { v: 2, t: 2 } } } }
    },
    resources: [{ name: RESOURCE.names, data: JSON.stringify({ a: { id: 'a', name: 'Rate', formulaOrRefString: "'Price list'!$A$9" } }) }]
  }) as unknown as Snapshot;

const stampOn = (snapshot: Snapshot, range: string): Stamp => ({
  id: 'x', sheetId: 's', range: parseRange(range), approverId: null, approverName: '', requestedBy: 'Ana', requestedAt: 1, stampedBy: 'Mags', stampedAt: 2,
  fingerprint: fingerprint(snapshot, 's', parseRange(range))
});

describe('a stamp', () => {
  const change = (edit: (s: Snapshot) => void, range = 'B1:B2') => {
    const before = workbook();
    const stamp = stampOn(before, range);
    const now = workbook();
    edit(now);
    return stampState(stamp, now);
  };

  it('goes out of date when anything the range depends on changes', () => {
    expect(change(() => {})).toBe('valid');
    expect(change((s) => (s.sheets.s!.cellData[0]![0]!.v = 11))).toBe('outdated');
    expect(change((s) => (s.sheets.r!.cellData[1]![0]!.v = 5))).toBe('outdated');
    // Through a name
    expect(change((s) => (s.sheets.r!.cellData[8]![0]!.v = 3))).toBe('outdated');
    expect(change((s) => (s.sheets.s!.cellData[0]![1]!.f = '=A1*3'))).toBe('outdated');
  });

  it('stays valid when something else changes, or only the date does', () => {
    expect(change((s) => (s.sheets.s!.cellData[0]![5]!.v = 'other'))).toBe('valid');
    expect(change((s) => (s.sheets.s!.cellData[2]![1]!.v = 2), 'B1:B3')).toBe('valid');
    expect(change((s) => (s.sheets.r!.name = 'Price list'))).toBe('valid');
  });

  it('is valid again when the change is undone', () => {
    const before = workbook();
    const stamp = stampOn(before, 'B1');
    before.sheets.s!.cellData[0]![0]!.v = 12;
    expect(stampState(stamp, before)).toBe('outdated');
    before.sheets.s!.cellData[0]![0]!.v = 10;
    expect(stampState(stamp, before)).toBe('valid');
  });

  it('locks its range and moves with it', () => {
    const stamp = stampOn(workbook(), 'B1:B2');
    expect(lockedBy([stamp], 's', parseRange('A1:C1'))).toBe(stamp);
    expect(lockedBy([stamp], 's', parseRange('C1'))).toBeFalsy();
    expect(lockedBy([{ ...stamp, stampedAt: null }], 's', parseRange('B1'))).toBeFalsy();
    const [moved] = moveStamps([stamp], { type: 'insert', axis: 'row', sheet: 's', at: 0, count: 2 });
    expect(moved!.range).toEqual(parseRange('B3:B4'));
  });
});

it('finds what an early edit feeds, through names and other sheets', () => {
  const fed = dependencyCheck(workbook(), [{ sheetId: 'r', row: 8, column: 0 }]);
  expect(fed('s', 0, 1)).toBe(true);
  expect(fed('s', 1, 1)).toBe(false);
  expect(dependencyCheck(workbook(), [{ sheetId: 'r', row: 1, column: 0 }])('s', 1, 1)).toBe(true);
});
