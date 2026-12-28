import { describe, expect, it } from 'vitest';
import { cleanDoc, cleanName } from '~/workbook/clean';
import { newWorkbook } from '~/workbook/doc';
import { writeCsv } from '~/xlsx/csv';
import { safeUrl } from '~/xlsx/links';
import { RESOURCE } from '~/xlsx/types';

describe('what somebody else wrote', () => {
  it('loses scripts in names', () => {
    expect(cleanName('Budget<script>alert(1)</script>')).toBe('Budgetalert(1)');
    expect(cleanName('<img src=x onerror=alert(1)>May')).toBe('May');
    expect(cleanName('<scr<b>ipt>x')).not.toMatch(/<\w/);
    expect(cleanName('a\u202Exslx.exe\u0000')).toBe('axslx.exe');
    expect(cleanName('Costs < 500 & rent > 20')).toBe('Costs < 500 & rent > 20');
  });

  it('loses links that run something', () => {
    for (const url of ['javascript:alert(1)', ' JaVaScRiPt:alert(1)', 'java\nscript:alert(1)', 'data:text/html,<script>', 'vbscript:x', 'file:///etc/passwd'])
      expect(safeUrl(url), url).toBeFalsy();
    for (const url of ['https://example.com/a', 'http://example.com', 'mailto:ana@example.com', '#Sheet2!A1']) expect(safeUrl(url), url).toBeTruthy();
  });

  it('is cleaned in the whole workbook', () => {
    const doc = newWorkbook('Shared', 'Calibri', 11);
    const sheet = doc.snapshot.sheets[doc.snapshot.sheetOrder[0]!]!;
    sheet.name = '<b>Plan</b>';
    const range = (url: string) => ({ startIndex: 0, endIndex: 1, rangeType: 0, rangeId: url, properties: { url } });
    sheet.cellData = {
      0: { 0: { v: 'x', p: { id: 'd', body: { dataStream: 'x\r\n', customRanges: [range('javascript:alert(1)'), range('https://example.com')] }, documentStyle: {} } } }
    } as unknown as typeof sheet.cellData;
    doc.snapshot.resources = [
      { name: RESOURCE.drawings, data: JSON.stringify({ [sheet.id]: { data: { a: { source: 'https://tracker.example/p.png' }, b: { source: 'data:image/png;base64,AAAA' }, c: { source: 'data:image/svg+xml;base64,AAAA' } }, order: ['a', 'b', 'c'] } }) }
    ];
    const clean = cleanDoc(doc);
    expect(sheet.name).toBe('Plan');
    expect(sheet.cellData[0]![0]!.p!.body!.customRanges).toHaveLength(1);
    expect(JSON.parse(clean.snapshot.resources![0]!.data)[sheet.id]).toEqual({ data: { b: { source: 'data:image/png;base64,AAAA' } }, order: ['b'] });
  });

  it('can’t start a formula from a shared .csv, and your own text stays as it is', () => {
    const doc = newWorkbook('Shared', 'Calibri', 11);
    const id = doc.snapshot.sheetOrder[0]!;
    doc.snapshot.sheets[id]!.cellData = { 0: { 0: { v: '=HYPERLINK("http://x")', t: 1 }, 1: { v: '+1 555 0100', t: 1 }, 2: { v: -5, t: 2 }, 3: { v: 'a, "b"', t: 1 } } };
    expect(writeCsv(doc.snapshot, id, { guard: true })).toContain(`"'=HYPERLINK(""http://x"")",'+1 555 0100,-5,"a, ""b"""`);
    expect(writeCsv(doc.snapshot, id, { guard: false })).toContain('+1 555 0100,-5');
    expect(writeCsv(doc.snapshot, id, { guard: false })).not.toContain("'+1");
  });
});
