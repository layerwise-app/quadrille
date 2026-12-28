import { writeFile, mkdir } from 'node:fs/promises';
import { functionNames } from '~/functions';
import { samples } from '~/samples';
import { Zip } from '~/xlsx/zip';
import type { SampleExtras } from '~/samples/extras';
import { cellName, contains, parseCell, parseRange } from '~/xlsx/refs';
import type { Snapshot } from '~/xlsx/types';
import { writeWorkbook } from '~/xlsx/write';
import { calculate } from './calculate';
import { addChart } from './chart';
import { crewSchedule } from './crew-schedule';
import { rentalQuote } from './rental-quote';
import { seasonBudget } from './season-budget';
import { stockCount } from './stock-count';

type SampleStamp = {
  sheetId: string;
  range: string;
  approverName: string;
  requestedBy: string;
  requestedAt: string;
  stampedBy?: string;
  stampedAt?: string;
  state: 'valid' | 'outdated' | 'waiting';
};
type Built = {
  snapshot: Snapshot;
  formulas: Record<string, Record<string, string>>;
  stamps: SampleStamp[];
};

const makers: Record<string, () => Built> = {
  'rental-quote': rentalQuote,
  'stock-count': stockCount,
  'season-budget': seasonBudget,
  'crew-schedule': crewSchedule
};

export async function build(): Promise<void> {
  await mkdir('public/samples', { recursive: true });
  const extras: Record<string, SampleExtras> = {};
  for (const [id, make] of Object.entries(makers)) {
    const { snapshot, formulas, stamps } = make();
    for (const [sheetId, cells] of Object.entries(formulas))
      for (const [ref, formula] of Object.entries(cells)) {
        const [row, column] = parseCell(ref);
        ((snapshot.sheets[sheetId]!.cellData[row] ??= {})[column] ??= {})!.f = formula;
      }
    const done = await calculate(snapshot, (sheetId, range) =>
      stamps.some(
        (s) =>
          s.state === 'valid' &&
          s.sheetId === sheetId &&
          contains(parseRange(s.range), range)
      )
    );
    const empty = Object.values(done.sheets).flatMap((sheet) =>
      Object.entries(sheet.cellData).flatMap(([r, row]) =>
        Object.entries(row)
          .filter(([, cell]) => cell?.f && (cell.v === undefined || String(cell.v).startsWith('#')))
          .map(([c, cell]) => `${sheet.name}!${cellName(+r, +c)} ${cell!.v} ${cell!.f}`)
      )
    );
    if (empty.length) throw new Error(`${id}: wrong results\n${empty.slice(0, 8).join('\n')}`);

    let { bytes } = writeWorkbook({
      original: null,
      snapshot: done,
      ops: [],
      customFunctions: functionNames
    });
    if (id === 'season-budget')
      bytes = addChart(bytes, done.sheets.year!, {
        title: 'Left over each month, plan and actual',
        labels: 'A5:A16',
        series: [
          { name: 'B4', values: 'B5:B16', color: 'B4BCDD' },
          { name: 'C4', values: 'C5:C16', color: '3B4BA3' }
        ],
        from: [6, 3],
        to: [13, 20]
      });
    if (id === 'season-budget') {
      // The home page lists them before it reads the file.
      const zip = Zip.open(bytes);
      const parts = zip.names().map((name) => ({ name, size: zip.bytes(name).length }));
      await writeFile('src/samples/parts.json', `${JSON.stringify({ [id]: parts }, null, 2)}\n`);
    }
    const sample = samples.find((s) => s.id === id);
    if (!sample) throw new Error(`${id} isn’t in src/samples/index.ts`);
    await writeFile(`public/samples/${sample.file}`, bytes);
    extras[id] = {
      formulas: Object.entries(formulas).flatMap(([sheetId, cells]) =>
        Object.entries(cells).map(([ref, formula]) => {
          const [row, column] = parseCell(ref);
          const sheet = done.sheets[sheetId]!;
          return {
            sheet: sheet.name,
            ref,
            formula,
            value: sheet.cellData[row]![column]!.v as string | number
          };
        })
      ),
      stamps: stamps.map(({ sheetId, ...stamp }) => ({
        sheet: done.sheets[sheetId]!.name,
        ...stamp
      }))
    };
    console.log(`${sample.file}: ${bytes.length.toLocaleString('en-US')} bytes`);
  }
  await writeFile('src/samples/extras.json', `${JSON.stringify(extras, null, 2)}\n`);
}
