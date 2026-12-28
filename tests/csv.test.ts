import { expect, it } from 'vitest';
import { openCsv } from '~/xlsx/csv';

const read = (bytes: Uint8Array) => {
  const opened = openCsv(bytes, { name: 'Test', maxCells: 1000 });
  const sheet = opened.snapshot.sheets[opened.snapshot.sheetOrder[0]!]!;
  return { ...opened.csv, at: (r: number, c: number) => sheet.cellData[r]?.[c]?.v };
};
const utf8 = (text: string) => new TextEncoder().encode(text);

it('finds the separator and the encoding of a .csv', () => {
  expect(read(utf8('Item,Price\nLamp,4.5\nGel,2'))).toMatchObject({ separator: ',', encoding: 'UTF-8' });
  const german = read(new Uint8Array([...'Gerät;Preis\nLämpe;4\nFolie;2'].map((c) => c.charCodeAt(0))));
  expect(german).toMatchObject({ separator: ';', encoding: 'Windows-1252' });
  expect(german.at(0, 0)).toBe('Gerät');
  const wide = 'Item\tPrice\nLamp\t4\n';
  const utf16 = new Uint8Array(2 + wide.length * 2);
  utf16.set([0xff, 0xfe]);
  [...wide].forEach((c, i) => (utf16[2 + i * 2] = c.charCodeAt(0)));
  expect(read(utf16)).toMatchObject({ separator: '\t', encoding: 'UTF-16' });
});

it('keeps ZIP codes and quoted text', () => {
  const { at } = read(utf8('ZIP,Note,Fee\n02134,"Lamp, ""new""\nin May",12\n45402,x,3\n'));
  expect([at(1, 0), at(1, 1), at(1, 2), at(2, 0)]).toEqual(['02134', 'Lamp, "new"\nin May', 12, 45402]);
});
