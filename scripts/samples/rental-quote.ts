import { day, WorkbookBuilder, type Value } from './builder';
import {
  AMBER, bold, date, dollars, entry, format, head, inset, money,
  percent, RED, right, soft, title, total, under, wrap
} from './looks';

/** Code, item, kind, rate per week, replacement value */
const PRICES: [string, string, string, number, number][] = [
  ['EL-19', 'Ellipsoidal, 19°, 575 W', 'Fixture', 16, 410],
  ['EL-26', 'Ellipsoidal, 26°, 575 W', 'Fixture', 14, 395],
  ['EL-36', 'Ellipsoidal, 36°, 575 W', 'Fixture', 14, 395],
  ['EL-50', 'Ellipsoidal, 50°, 575 W', 'Fixture', 16, 410],
  ['EL-LED', 'Ellipsoidal, LED, warm white', 'Fixture', 55, 1980],
  ['FR-6', 'Fresnel, 6 in, 750 W', 'Fixture', 9, 235],
  ['FR-8', 'Fresnel, 8 in, 1 kW', 'Fixture', 12, 320],
  ['PAR-64', 'PAR 64 can, black', 'Fixture', 7, 85],
  ['PAR-L', 'PAR, LED, 5 color', 'Fixture', 28, 690],
  ['CY-3', 'Cyc light, 3 cell', 'Fixture', 34, 720],
  ['MH-S', 'Moving spot, LED, 250 W', 'Moving light', 140, 5400],
  ['MH-W', 'Moving wash, LED, zoom', 'Moving light', 120, 4650],
  ['FS-1', 'Follow spot with stand', 'Fixture', 75, 1850],
  ['DP-6', 'Dimmer pack, 6 × 2.4 kW', 'Power', 45, 1450],
  ['CON-S', 'Console, 2 universe', 'Control', 160, 3900],
  ['HZ-1', 'Hazer, with 1 gal fluid', 'Effects', 60, 980],
  ['BM-10', 'Boom, 10 ft, 50 lb base', 'Rigging', 14, 145],
  ['TR-10', 'Box truss, 12 in × 10 ft', 'Rigging', 22, 460],
  ['CB-25', 'Stage pin cable, 25 ft', 'Cable', 3, 48],
  ['CB-50', 'Stage pin cable, 50 ft', 'Cable', 3, 79]
];

const LINES: [string, number, string | null][] = [
  ['EL-19', 8, 'Box booms'],
  ['EL-26', 24, 'FOH and 1st electric'],
  ['EL-36', 30, null],
  ['EL-50', 0, 'They found their own'],
  ['FR-8', 10, null],
  ['PAR-L', 12, 'Backlight, set to 9 channel'],
  ['CY-3', 6, null],
  ['MH-S', 4, 'Simone programs Tuesday'],
  ['DP-6', 8, null],
  ['CON-S', 1, 'With monitor and wing'],
  ['FS-1', 2, null],
  ['HZ-1', 1, 'Check w/ their alarm company!!'],
  ['BM-10', 8, null],
  ['CB-25', 60, null],
  ['CB-50', 24, 'Mark theirs with white tape']
];

export function rentalQuote() {
  const book = new WorkbookBuilder('Rental quote');
  const q = book.sheet('quote', 'Quote', 60, 14);
  q.widths([72, 218, 52, 56, 84, 72, 96, 216]);
  q.set('A1', 'Ferris & Dole', title).height(1, 28);
  q.set('A2', 'Stage lighting, repaired and rented. 1140 Webster St, Dayton, OH 45404', soft);
  q.set('A3', '(937) 555-0142, rentals@ferrisdole.example', soft);
  q.set('G1', 'QUOTE', { ...title, ...right }).set('H1', 'Q-2718', { ...bold, ...inset, fs: 16 });

  const facts: [string, Value, string, Value][] = [
    ['For', 'Huffman Street Players', 'Quote date', day('2026-12-18')],
    ['Attn.', 'Carmen Whitfield, production mgr.', 'Good until', '=H5+30'],
    ['Show', 'Our Town, 9 performances', 'Load-in', day('2027-02-25')],
    ['Weeks', 2, 'Workdays to load-in', null],
    ['Tax exempt', 'No', 'Written by', 'Tasha Okafor']
  ];
  facts.forEach(([a, b, c, d], i) => {
    const row = i + 5;
    q.set(`A${row}`, a, soft).set(`B${row}`, b, { ht: 1 });
    q.set(`G${row}`, c, { ...soft, ...right }).set(`H${row}`, d, inset);
    q.style(`A${row}:H${row}`, under);
  });
  q.style('H5:H7', date).style('B8:B9', entry);
  q.note('B9', 'They said they have the certificate but nobody has sent it. TO', 60);

  q.row('A11', ['Code', 'Item', 'Qty', 'Weeks', 'Rate', 'Discount', 'Amount', 'Remarks'], head)
    .height(11, 24)
    .style('C11:G11', right)
    .style('H11', inset);
  const first = 12;
  LINES.forEach(([code, qty, remark], i) => {
    const r = first + i;
    q.set(`A${r}`, code, entry)
      .set(`B${r}`, `=VLOOKUP(A${r},PriceList,2,FALSE)`)
      .set(`C${r}`, qty, entry)
      .set(`D${r}`, '=Weeks')
      .set(`E${r}`, code.startsWith('CB') ? null : `=VLOOKUP(A${r},PriceList,4,FALSE)`, money)
      .set(`F${r}`, code.startsWith('CB') ? 0 : null, percent)
      .set(`G${r}`, `=ROUND(C${r}*D${r}*E${r}*(1-F${r}),2)`, money);
    if (remark) q.set(`H${r}`, remark, { ...soft, ...inset });
    q.style(`A${r}:H${r}`, under);
  });
  const last = first + LINES.length - 1;
  const gone = first + LINES.findIndex((l) => l[1] === 0);
  q.style(`A${gone}:G${gone}`, { st: { s: 1 }, ...soft });

  const s = last + 2;
  q.set(`A${s}`, 'Labor and delivery', bold);
  q.row(`A${s + 1}`, ['LAB', 'Focus call, 2 electricians', 10, 'hours', 38], under)
    .row(`A${s + 2}`, ['DEL', 'Delivery and pickup', 1, 'trip', 185], under)
    .row(`A${s + 3}`, ['HZ-F', 'Haze fluid, extra gal.', 1, 'ea.', 0], under);
  for (const r of [s + 1, s + 2, s + 3]) {
    q.set(`G${r}`, `=ROUND(C${r}*E${r},2)`, money)
      .style(`A${r}:H${r}`, under)
      .style(`C${r}`, entry)
      .style(`D${r}`, right)
      .style(`E${r}`, { ...money, ...entry });
  }
  q.set(`H${s + 2}`, 'Side door on Huffman, call Ty', { ...soft, ...inset });
  q.set(`H${s + 3}`, 'Ruben said throw it in', { ...soft, ...inset });

  const t = s + 5;
  const sums: [string, string][] = [
    ['Rental', `=SUM(G${first}:G${last})`],
    ['Labor and delivery', `=SUM(G${s + 1}:G${s + 3})`],
    ['Tax', `=IF(TaxExempt="Yes",0,ROUND((G${t}+G${t + 1})*TaxRate,2))`],
    ['Total', `=SUM(G${t}:G${t + 2})`],
    ['Deposit due with signature', `=ROUND(G${t + 3}*DepositRate,2)`],
    ['Balance due at load-in', `=G${t + 3}-G${t + 4}`]
  ];
  sums.forEach(([label, formula], i) =>
    q.set(`F${t + i}`, label, right).set(`G${t + i}`, formula, i === 3 ? dollars : money)
  );
  q.set(`H${t + 2}`, '=TaxRate', { ...format('0.0#%" Montgomery County"'), ...soft, ...inset });
  q.set(`H${t + 4}`, '=DepositRate', { ...format('0%" of the total"'), ...soft, ...inset });
  q.style(`E${t + 3}:G${t + 3}`, total);
  q.set(`A${t}`, 'Replacement value of this rental', soft);
  q.set(
    `A${t + 1}`,
    `=SUMPRODUCT(C${first}:C${last},SUMIF('Price list'!A5:A24,A${first}:A${last},'Price list'!E5:E24))`,
    { ...dollars, ht: 1 }
  ).merge(`A${t + 1}:B${t + 1}`);
  q.set(`A${t + 2}`, 'Please insure the rental for this amount.', soft);
  q.set(`A${t + 7}`, 'Lamps that burn out in normal use are on us. Return cable coiled over-under, please, or Dee will cry.', {
    ...soft, ...wrap
  })
    .merge(`A${t + 7}:H${t + 7}`)
    .height(t + 7, 22);

  q.freeze(11, 0);
  q.check(`A${first}:A${last}`, {
    type: 'list',
    formula1: "='Price list'!$A$5:$A$24",
    errorTitle: 'Not on the price list',
    error: 'Pick a code from the Price list sheet, or add it there first.'
  });
  q.check(`C${first}:C${last}`, {
    type: 'whole',
    operator: 'greaterThanOrEqual',
    formula1: '0',
    error: 'Whole pieces only.'
  });
  q.check('B9', { type: 'list', formula1: 'Yes,No' });
  q.when(`F${first}:F${last}`, `=F${first}>0`, { bl: 1, cl: { rgb: '#2F46B0' } });
  q.when('H6', '=AND(H6<TODAY(),TODAY()<H7)', RED);
  q.when(`A${first}:H${last}`, `=AND($C${first}=0,$A${first}<>"")`, { bg: { rgb: '#F1F1F4' } });

  const p = book.sheet('prices', 'Price list', 60, 12);
  p.widths([72, 218, 104, 84, 96, 28, 92, 84, 28, 92, 84]);
  p.set('A1', 'Price list', title).height(1, 28);
  p.set('A2', 'Rates per week, from September 1, 2026', soft);
  p.row('A4', ['Code', 'Item', 'Kind', 'Per week', 'Replace at'], head).style('D4:E4', right);
  PRICES.forEach((row, i) => {
    const r = i + 5;
    p.row(`A${r}`, row, under).style(`D${r}:E${r}`, money);
  });
  p.note('D6', 'Who changed this rate? It was 12.00 in November. LD', 60).style('D6', AMBER);
  p.note('D9', 'Leave at 55 until we have 12 of them. MF', 60);
  p.set('G3', 'Quantity discount', bold).set('J3', 'Cable, each', bold);
  p.row('G4', ['From', 'Discount'], { ...head, ...right });
  p.row('J4', ['From', 'Per week'], { ...head, ...right });
  [[1, 0], [12, 0.05], [24, 0.1], [48, 0.15]].forEach((row, i) =>
    p.row(`G${i + 5}`, row, under).style(`H${i + 5}`, percent)
  );
  [[1, 3], [20, 2.5], [50, 2], [100, 1.6]].forEach((row, i) =>
    p.row(`J${i + 5}`, row, under).style(`K${i + 5}`, money)
  );
  p.set('G11', 'Settings', bold);
  p.set('G12', 'Sales tax', under).set('H12', 0.075, { ...format('0.0#%'), ...entry, ...under });
  p.set('G13', 'Deposit', under).set('H13', 0.4, { ...percent, ...entry, ...under });
  p.set('G15', 'Cable is priced by the piece from the small table, not from column D.', {
    ...soft, ...wrap
  })
    .merge('G15:K16');
  p.freeze(4, 0);

  book
    .name('PriceList', "'Price list'!$A$5:$E$24")
    .name('QuantityBreaks', "'Price list'!$G$5:$H$8")
    .name('CableBreaks', "'Price list'!$J$5:$K$8")
    .name('TaxRate', "'Price list'!$H$12")
    .name('DepositRate', "'Price list'!$H$13")
    .name('TaxExempt', 'Quote!$B$9')
    .name('Weeks', 'Quote!$B$8');

  return {
    snapshot: book.build(),
    /** Formulas that only run in this app, and stamps */
    formulas: {
      quote: Object.fromEntries([
        ['H8', '=WORKDAYSLEFT(H7)'],
        ...LINES.map(([code], i) => {
          const r = first + i;
          return code.startsWith('CB')
            ? [`E${r}`, `=TIERPRICE(C${r},CableBreaks)`]
            : [`F${r}`, `=IF(C${r}=0,0,TIERPRICE(C${r},QuantityBreaks))`];
        })
      ]) as Record<string, string>
    },
    stamps: [
      {
        sheetId: 'quote',
        range: `F${t}:G${t + 5}`,
        approverName: 'Leon Dole',
        requestedBy: 'Tasha Okafor',
        requestedAt: '2026-12-18',
        state: 'waiting' as const
      }
    ]
  };
}
