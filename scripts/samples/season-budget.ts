import { cellName } from '~/xlsx/refs';
import { day, WorkbookBuilder } from './builder';
import { bold, center, entry, format, head, inset, right, soft, title, total, under, whole } from './looks';

const MONTHS = ['Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'];
/** The 1st of a month, which cells show as Jul 2026 */
const monthStart = (m: number) =>
  day(`${m < 6 ? 2026 : 2027}-${String(((m + 6) % 12) + 1).padStart(2, '0')}-01`);
const MONTH = format('mmm yyyy');

/** Months with a full actual column; December is half entered. */
const DONE = 5;

type Line = [name: string, plan: number[], actual: number[]];
const INCOME: Line[] = [
  ['Rentals', [21000, 18500, 34000, 46000, 39500, 41000, 19500, 28000, 37500, 44000, 48500, 40500], [22340, 17115, 36890, 44210, 41385.5, 23870]],
  ['Repairs', [6200, 7400, 8800, 7200, 5900, 4800, 9600, 9200, 7000, 6100, 5400, 6600], [5980, 8145, 9312.75, 6640, 6205, 2890]],
  ['Counter sales', [3100, 3000, 5200, 6100, 5600, 5000, 2600, 3300, 4700, 5300, 5900, 4400], [2874.6, 3391.15, 5046.4, 6822.35, 5130.9, 3307.2]],
  ['Crew', [9000, 5200, 12400, 18800, 15000, 16500, 4200, 9800, 13600, 17200, 21000, 18400], [9620, 4480, 13055, 20310, 14640, 8800]]
];
const COSTS: Line[] = [
  ['Rentals', [9400, 9400, 13800, 16200, 14600, 14900, 9200, 11400, 14200, 15800, 16900, 15200], [9187.4, 10422.1, 14260, 15871.33, 15004.85, 8019.4]],
  ['Repairs', [5100, 5600, 6200, 5500, 4900, 4500, 6700, 6500, 5400, 5000, 4800, 5200], [5342.18, 5510.9, 7118.45, 5230, 4711.6, 2466]],
  ['Counter sales', [2100, 2050, 3500, 4000, 3700, 3300, 1800, 2250, 3150, 3500, 3900, 2950], [1986.3, 2277.45, 3402.1, 4561.8, 3388.25, 2140.15]],
  ['Crew', [7200, 4300, 9900, 14700, 11800, 12900, 3500, 7800, 10700, 13500, 16400, 14400], [7710, 3622.5, 10388, 17245, 11380.75, 6912.5]],
  ['Shop and office', [11800, 11800, 12200, 12200, 12600, 13400, 13400, 12600, 12200, 12200, 11800, 11800], [11764.2, 12988.6, 12105.75, 12211.4, 12874.3, 9870.6]]
];

export function seasonBudget() {
  const book = new WorkbookBuilder('Season budget');
  const b = book.sheet('budget', 'Budget', 60, 30);
  b.widths([132, ...Array.from({ length: 24 }, () => 80), 18, 92, 92, 92]);
  b.set('A1', 'Season budget, July 2026 to June 2027', title).height(1, 28);
  b.set('A2', 'By department. A month is closed when Mags or Leon has stamped it; then ask before touching it.', soft);
  const first = 6;
  const sections: [string, Line[]][] = [['Income', INCOME], ['Costs', COSTS]];
  b.set('A5', 'Department').style('A4:Y5', head).height(5, 22);
  MONTHS.forEach((_, m) => {
    const c = 1 + m * 2;
    b.set(cellName(3, c), monthStart(m), { ...MONTH, ...center })
      .merge(`${cellName(3, c)}:${cellName(3, c + 1)}`)
      .set(cellName(4, c), 'Plan', right)
      .set(cellName(4, c + 1), 'Actual', right);
  });
  b.set('AA4', 'Season').merge('AA4:AC4');
  b.row('AA5', ['Plan', 'Actual', 'To go']).style('AA4:AC5', { ...head, ...right }).style('AA4:AC4', center);

  let row = first;
  const totals: Record<string, number> = {};
  const letter = (c: number) => cellName(0, c).replace('1', '');
  const season = (r: number) =>
    b.set(`AA${r}`, `=SUMIF($B$5:$Y$5,"Plan",$B${r}:$Y${r})`)
      .set(`AB${r}`, `=SUMIF($B$5:$Y$5,"Actual",$B${r}:$Y${r})`)
      .set(`AC${r}`, `=AA${r}-AB${r}`)
      .style(`AA${r}:AC${r}`, whole);
  for (const [name, lines] of sections) {
    b.set(`A${row}`, name, bold);
    const from = ++row;
    for (const [label, plan, actual] of lines) {
      b.set(`A${row}`, label, under);
      MONTHS.forEach((_, m) => {
        const c = 1 + m * 2;
        b.set(cellName(row - 1, c), plan[m]!, { ...whole, ...soft });
        b.set(cellName(row - 1, c + 1), actual[m] ?? null, { ...whole, ...entry });
      });
      b.style(`B${row}:Y${row}`, under);
      season(row);
      b.style(`AA${row}:AC${row}`, under);
      row++;
    }
    b.set(`A${row}`, `Total ${name.toLowerCase()}`);
    for (let c = 1; c <= 24; c++)
      b.set(cellName(row - 1, c), `=SUM(${letter(c)}${from}:${letter(c)}${row - 1})`, whole);
    season(row);
    b.style(`A${row}:Y${row}`, total).style(`AA${row}:AC${row}`, total);
    totals[name] = row;
    row += 2;
  }
  const net = row;
  b.set(`A${net}`, 'Left over');
  for (let c = 1; c <= 24; c++)
    b.set(cellName(net - 1, c), `=${letter(c)}${totals.Income}-${letter(c)}${totals.Costs}`, whole);
  season(net);
  b.style(`A${net}:Y${net}`, total).style(`AA${net}:AC${net}`, total);
  b.set(`A${net + 3}`, 'Whole dollars shown, cents kept.', soft);
  b.set(`A${net + 4}`, 'Dec is only through the 15th.', soft);
  b.freeze(5, 1);

  // Income under plan or costs over plan by more than 10%, once it's entered
  const [i0, i1, c0, c1] = [first + 1, totals.Income! - 1, totals.Income! + 3, totals.Costs! - 1];
  b.when(`B${i0}:Y${i1}`, `=AND(B$5="Actual",B${i0}<>"",B${i0}<0.9*A${i0})`, { cl: { rgb: '#A3262F' }, bl: 1 });
  b.when(`B${c0}:Y${c1}`, `=AND(B$5="Actual",B${c0}<>"",B${c0}>1.1*A${c0})`, { cl: { rgb: '#A3262F' }, bl: 1 });
  b.check(`B${i0}:Y${i1} B${c0}:Y${c1}`, { type: 'decimal', operator: 'greaterThanOrEqual', formula1: '0', error: 'Enter costs as positive numbers.' });
  const cell = (month: number, actual: boolean, r: number) => `${letter(1 + month * 2 + (actual ? 1 : 0))}${r}`;
  b.note(cell(1, true, c0 + 4), 'Van transmission. Sorry. TH', 48);
  b.note(cell(3, true, c0 + 3), 'Pat’s overtime from the 24th, added after Leon signed. MF', 60);
  b.note(cell(6, false, i0), 'Who cut January? I had 24,000 here. RO', 48);

  const y = book.sheet('year', 'By month', 40, 14);
  y.widths([92, 92, 92, 92, 100, 28, 80, 80, 80, 80, 80, 80, 80]);
  y.set('A1', 'By month', title).height(1, 28);
  y.set('A2', 'What’s left after costs', soft);
  y.row('A4', ['Month', 'Plan', 'Actual', 'Difference', 'Approved'], head).style('B4:D4', right).style('E4', inset);
  const block = (m: number) => `${cellName(3, 1 + m * 2)}:${cellName(net - 1, 2 + m * 2)}`;
  MONTHS.forEach((_, m) => {
    const r = m + 5;
    y.set(`A${r}`, monthStart(m), { ...MONTH, ht: 1 })
      .set(`B${r}`, `=Budget!${cell(m, false, net)}`, whole)
      .set(`C${r}`, m <= DONE ? `=Budget!${cell(m, true, net)}` : null, whole)
      .set(`D${r}`, `=IF(C${r}="","",C${r}-B${r})`, format('+#,##0;[Red]-#,##0;0'))
      .style(`E${r}`, inset)
      .style(`A${r}:E${r}`, under);
  });
  y.set('A17', 'So far');
  y.set('B17', '=SUMIF(C5:C16,"<>",B5:B16)', whole)
    .set('C17', '=SUM(C5:C16)', whole)
    .set('D17', '=C17-B17', format('+#,##0;[Red]-#,##0;0'))
    .set('E17', '=COUNTIF(E5:E16,"Yes")&" of 12"')
    .style('E17', inset)
    .style('A17:E17', total);
  y.when('E5:E16', '=E5="Yes"', { cl: { rgb: '#2F46B0' }, bl: 1 });

  return {
    snapshot: book.build(),
    formulas: {
      year: Object.fromEntries(
        MONTHS.map((_, m) => [`E${m + 5}`, `=IF(STAMPED(Budget!${block(m)}),"Yes","Not yet")`])
      ) as Record<string, string>
    },
    stamps: [
      ['Marguerite Ferris', '2026-08-05', 'valid'],
      ['Leon Dole', '2026-09-04', 'valid'],
      ['Marguerite Ferris', '2026-10-06', 'valid'],
      ['Leon Dole', '2026-11-05', 'outdated'],
      ['', '', 'waiting']
    ].map(([by, on, state], m) => ({
      sheetId: 'budget',
      range: block(m),
      approverName: state === 'waiting' ? 'Leon Dole' : by!,
      requestedBy: 'Tasha Okafor',
      requestedAt: on || '2026-12-03',
      ...(on ? { stampedBy: by!, stampedAt: on } : {}),
      state: state as 'valid' | 'outdated' | 'waiting'
    }))
  };
}
