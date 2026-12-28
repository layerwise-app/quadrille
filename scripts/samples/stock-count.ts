import { day, WorkbookBuilder } from './builder';
import { AMBER, bold, date, format, head, inset, RED, right, soft, title, total, under, whole } from './looks';

/** The same numbers on every build. */
function chance(seed: number) {
  let state = seed;
  return () => {
    state = (state * 1664525 + 1013904223) % 4294967296;
    return state / 4294967296;
  };
}

type Item = { code: string; item: string; kind: string; bin: string; count: number; reorder: number };

const pad = (n: number) => String(n).padStart(2, '0');

/** Family, sizes, where it's kept, how many there usually are, when to buy */
function items(): Item[] {
  const random = chance(2718);
  const list: Item[] = [];
  const add = (code: string, item: string, kind: string, bin: string, usual: number, reorder: number) => {
    // Most shelves are near the usual number, and some were raided.
    const mood = random();
    const factor = mood < 0.16 ? 0.25 + random() * 0.6 : 0.85 + random() * 0.45;
    list.push({ code, item, kind, bin, count: Math.round(usual * factor), reorder });
  };
  const fixtures: [string, string, string[], number, number][] = [
    ['EL', 'Ellipsoidal 575 W', ['19°', '26°', '36°', '50°', '15–30° zoom', '25–50° zoom'], 46, 36],
    ['EB', 'Ellipsoidal body, no lens', ['black', 'white'], 9, 6],
    ['LT', 'Lens tube', ['14°', '19°', '26°', '36°', '50°', '70°', '90°'], 14, 8],
    ['EL-LED', 'Ellipsoidal LED', ['warm white', '5 color'], 12, 8],
    ['FR', 'Fresnel', ['6 in 750 W', '8 in 1 kW', '8 in 2 kW'], 24, 18],
    ['PAR', 'PAR 64 can', ['black', 'chrome', 'short nose'], 40, 24],
    ['PAR-S', 'PAR 16 birdie', ['black', 'white'], 18, 10],
    ['PAR-L', 'PAR LED', ['5 color', 'RGBW', 'battery'], 22, 16],
    ['CY', 'Cyc light', ['1 cell', '3 cell', 'LED 8 ft'], 10, 8],
    ['SC', 'Scoop', ['14 in', '18 in'], 6, 4],
    ['ST', 'Strip light', ['6 ft, 3 circuit', '8 ft, 4 circuit'], 8, 6],
    ['MH-S', 'Moving spot', ['LED 250 W', 'LED 500 W'], 7, 6],
    ['MH-W', 'Moving wash', ['LED zoom', 'LED 19 × 15 W'], 10, 8],
    ['FS', 'Follow spot', ['575 W', 'LED 450 W'], 3, 2],
    ['WL', 'Work light', ['LED 100 W', 'halogen 500 W'], 9, 6],
    ['UV', 'UV wash', ['LED 4 ft'], 4, 4]
  ];
  fixtures.forEach(([code, name, sizes, usual, reorder], f) =>
    sizes.forEach((size, i) =>
      add(`${code}-${pad(i + 1)}`, `${name}, ${size}`, 'Fixture', `A${pad(f + 1)}-${1 + (i % 4)}`, usual / (1 + i * 0.12), Math.round(reorder / (1 + i * 0.12)))
    )
  );
  const cables: [string, string, string, number[], number][] = [
    ['SP', 'Stage pin cable, 12/3', 'C', [3, 5, 10, 15, 25, 50, 75, 100], 64],
    ['ED', 'Edison extension, 12/3', 'C', [3, 6, 10, 15, 25, 50, 100], 40],
    ['TL', 'Twist-lock cable, L5-20', 'C', [5, 10, 25, 50, 100], 22],
    ['TC', 'Locking power jumper, blue to white', 'C', [2, 3, 5, 6, 10, 15, 25, 50], 34],
    ['TI', 'Locking power, Edison to blue', 'C', [3, 6, 10, 25], 18],
    ['D5', 'DMX 5 pin', 'D', [2, 3, 5, 10, 15, 25, 50, 75, 100, 150, 200], 30],
    ['D3', 'DMX 3 pin', 'D', [3, 5, 10, 25, 50, 100], 16],
    ['E6', 'Cat 6 on a reel, rugged ends', 'D', [10, 25, 50, 100, 150, 250, 300], 8],
    ['FI', 'Feeder, 4/0, set of 5', 'E', [5, 10, 25, 50, 100], 3],
    ['F2', 'Feeder, 2 AWG, set of 5', 'E', [10, 25, 50, 100], 4],
    ['SO', 'Socapex, 12/14', 'E', [10, 25, 50, 75, 100, 125, 150, 200], 9],
    ['CX', 'Cam jumper', 'E', [3, 5, 10], 6],
    ['L6', 'L21-30 cable', 'E', [10, 25, 50, 100], 7],
    ['SD', 'SDI video, BNC', 'D', [10, 25, 50, 100, 200, 300], 6],
    ['HX', 'Headset cable, XLR 3', 'D', [25, 50, 100], 9]
  ];
  cables.forEach(([code, name, aisle, lengths, usual], f) =>
    lengths.forEach((feet, i) =>
      add(`${code}-${feet}`, `${name}, ${feet} ft`, 'Cable', `${aisle}${pad(f + 1)}-${1 + (i % 5)}`, usual / (1 + Math.abs(i - 2) * 0.3), Math.max(2, Math.round((usual * 0.72) / (1 + Math.abs(i - 2) * 0.3))))
    )
  );
  const parts: [string, string, string, string, string[], number][] = [
    ['TF', 'Two-fer', 'Adapter', 'F', ['stage pin', 'Edison', 'twist-lock', 'blue locking'], 22],
    ['BO', 'Socapex breakout', 'Adapter', 'F', ['stage pin', 'Edison', 'L6-20', 'blue locking'], 9],
    ['BI', 'Socapex break-in', 'Adapter', 'F', ['stage pin', 'Edison', 'L6-20'], 7],
    ['AD', 'Adapter', 'Adapter', 'F', ['stage pin M to Edison F', 'Edison M to stage pin F', 'twist-lock M to Edison F', 'Edison M to twist-lock F', '20 A M to 15 A F', 'L6-20 M to blue F', 'stage pin M to blue F', 'L21-30 to 3 × Edison', 'cam ground tee', 'cam female turnaround'], 18],
    ['DA', 'DMX adapter', 'Adapter', 'F', ['3 pin M to 5 pin F', '5 pin M to 3 pin F', '5 pin turnaround', '3 pin turnaround', 'terminator, 5 pin', 'terminator, 3 pin', 'RJ45 to 5 pin F', 'RJ45 to 5 pin M'], 14],
    ['CL', 'Clamp', 'Rigging', 'G', ['C-clamp, cast', 'half coupler, black', 'half coupler, silver', 'swivel coupler', 'right-angle coupler', 'mega clamp', 'beam clamp, 3/8 in', 'floor stand', 'pipe end clamp', 'truss hook', 'eye coupler', 'trigger clamp'], 48],
    ['SF', 'Safety cable', 'Rigging', 'G', ['24 in black', '30 in black', '30 in silver', '48 in black'], 130],
    ['PI', 'Pipe, 1.5 in schedule 40', 'Rigging', 'H', ['2 ft', '4 ft', '5 ft', '6 ft', '8 ft', '10 ft', '12 ft', '21 ft'], 12],
    ['BA', 'Boom base', 'Rigging', 'H', ['25 lb', '50 lb', '75 lb', 'folding'], 12],
    ['TR', 'Box truss, 12 in', 'Rigging', 'H', ['2 ft', '4 ft', '5 ft', '8 ft', '10 ft', 'corner, 2 way', 'corner, 3 way', 'base plate', 'hinge pair'], 7],
    ['SN', 'Stand', 'Rigging', 'H', ['crank, 12 ft', 'crank, 16 ft', 'tripod, 9 ft', 'T-bar', 'mic base, short'], 7],
    ['SH', 'Shackle and sling', 'Rigging', 'G', ['1/2 in shackle', '5/8 in shackle', '3 ft roundsling', '6 ft roundsling', 'steel 5 ft', 'steel 10 ft'], 26],
    ['AC', 'Accessory', 'Accessory', 'J', ['gel frame, 6.25 in', 'gel frame, 7.5 in', 'gel frame, 10 in', 'gobo holder, A', 'gobo holder, B', 'gobo holder, M', 'iris, drop-in', 'donut, 6.25 in', 'top hat, 6.25 in', 'half hat, 6.25 in', 'barn door, 7.5 in', 'barn door, 10 in', 'color scroller, 7.5 in', 'glass gobo holder', 'side arm, 12 in', 'side arm, 24 in', 'I-Cue mirror', 'gobo rotator, 2 slot'], 26],
    ['LA', 'Lamp', 'Lamp', 'K', ['575 W 115 V long life', '575 W 115 V', '750 W 115 V', '750 W 120 V, fresnel', '1 kW 120 V, fresnel', '2 kW 120 V', 'PAR 64 NSP', 'PAR 64 MFL', 'PAR 64 WFL', 'PAR 16 50 W', 'cyc 1 kW, double end', 'cyc 500 W, double end', 'follow spot 575 W', 'moving spot 700 W', 'scoop 1 kW', 'ghost light, 60 W'], 30],
    ['GL', 'Gel sheet, 20 × 24 in', 'Consumable', 'L', ['light frost', 'silk', 'heavy frost', 'pale amber', 'straw', 'light pink', 'salmon', 'steel blue', 'pale blue', 'primary blue', 'congo', 'lavender', 'moss green', 'fire red', 'full CTB', 'half CTB', 'full CTO', 'half CTO', 'ND 0.3', 'ND 0.6'], 19],
    ['CN', 'Consumable', 'Consumable', 'L', ['gaff tape, black 2 in', 'gaff tape, white 2 in', 'gaff tape, black 4 in', 'glow tape, 1/2 in', 'spike tape, neon set', 'tie line, 1/8 in, 600 ft', 'black foil, 12 in', 'black foil, 24 in', 'electrical tape, 5 color', 'cable ties, 11 in, bag', 'hook and loop, roll', 'haze fluid, 1 gal', 'fog fluid, 1 gal', 'batteries, AA, box', 'batteries, 9 V, box', 'contact cleaner', 'compressed air', 'marker, silver'], 14],
    ['CT', 'Control', 'Control', 'B', ['console, 1 universe', 'console, 2 universe', 'console, 4 universe', 'fader wing', 'node, 2 port', 'node, 4 port', 'node, 8 port', 'splitter, 1 × 5', 'splitter, 1 × 8', 'wireless DMX transmitter', 'wireless DMX receiver', 'focus remote', 'network switch, 8 port', 'monitor, 22 in', 'touch monitor, 22 in', 'DMX tester'], 5],
    ['PW', 'Power', 'Power', 'B', ['dimmer pack, 4 × 1.2 kW', 'dimmer pack, 6 × 2.4 kW', 'dimmer rack, 24 × 2.4 kW', 'dimmer rack, 48 × 2.4 kW', 'relay pack, 6 × 20 A', 'distro, 100 A', 'distro, 200 A', 'distro, 400 A', 'spider box', 'quad box, 12/3', 'power strip, 6 ft', 'UPS, 1500 VA', 'dimmer module, dual 2.4 kW', 'meter, clamp'], 6],
    ['RP', 'Repair part', 'Repair part', 'M', ['lamp base, G9.5', 'lamp base, 2 pin', 'reflector, 575 W', 'cap assembly', 'shutter set, 4', 'yoke, black', 'yoke bolt and knob', 'power supply, PAR LED', 'driver board, PAR LED', 'LED engine, warm white', 'fan, 80 mm', 'fan, 40 mm', 'belt, pan', 'belt, tilt', 'stage pin plug, M', 'stage pin plug, F', 'Edison plug, M', 'Edison plug, F', 'blue connector, in', 'white connector, out', 'XLR 5 pin, M', 'XLR 5 pin, F', 'XLR 3 pin, M', 'XLR 3 pin, F', 'high-temp wire, 25 ft', 'strain relief', 'fuse, 20 A, box', 'thermal paste'], 17]
  ];
  parts.forEach(([code, name, kind, aisle, sizes, usual], f) =>
    sizes.forEach((size, i) =>
      add(`${code}-${pad(i + 1)}`, `${name}, ${size}`, kind, `${aisle}${pad((f % 9) + 1)}-${1 + (i % 6)}`, Math.max(1, usual * (0.45 + random() * 1.1)), Math.max(1, Math.round(usual * 0.5)))
    )
  );
  return list;
}

const REMARKS: Record<string, string> = {
  'EL-02': '3 on Ruben’s bench',
  'EL-05': '1 missing its lens clip',
  'LT-06': 'Lent to the high school, back in Jan.',
  'PAR-02': 'chrome ones are ugly but they rent',
  'MH-S-01': '2 out at the Loft job until 1/4',
  'FS-02': 'waiting on ballast',
  'SP-25': 'recount, Ty got 71',
  'SP-3': 'who keeps cutting these',
  'D5-50': '4 marked BAD, not counted',
  'E6-300': 'reel handle broken',
  'SO-150': '',
  'CL-07': 'WRONG BIN, found in G02',
  'SF-02': 'stopped counting at 160',
  'GL-10': 'half sheets not counted',
  'GL-12': 'pitch the sun-faded ones',
  'CN-12': 'full jugs only',
  'CN-01': 'ask Mags before ordering, got a deal',
  'LA-02': 'old stock, use 1st',
  'CT-12': 'battery door gone',
  'RP-10': 'on order, 1/12',
  'PW-14': 'Jonah has it',
  'TR-07': 'dented, DO NOT RENT',
  'UV-01': '?'
};

export function stockCount() {
  const all = items();
  if (all.length !== 340) throw new Error(`${all.length} items instead of 340`);
  const book = new WorkbookBuilder('Stock count');
  const s = book.sheet('count', 'Count', 400, 14);
  s.widths([84, 288, 104, 70, 90, 104, 76, 118, 56, 260]);
  s.set('A1', 'Stock count', title).height(1, 28);
  s.set('A2', 'Counted December 14 to 16, 2026. Blue numbers are typed in, the rest is worked out.', soft);
  s.row('A4', ['Code', 'Item', 'Kind', 'Bin', 'Counted', 'Reorder at', 'Short', 'Last count', 'By', 'Remarks'], head)
    .height(4, 24)
    .style('E4:G4', right)
    .style('H4', inset);
  const first = 5;
  const last = first + all.length - 1;
  const random = chance(1914);
  const by = ['DW', 'DW', 'DW', 'RO', 'TH', 'DW', 'JR'];
  all.forEach((x, i) => {
    const r = first + i;
    // 3 days of counting, and a few shelves nobody got to
    const skipped = random() < 0.035;
    const counted = skipped ? day('2026-09-02') + Math.floor(random() * 3) : day('2026-12-14') + Math.floor(i / 130);
    s.set(`A${r}`, x.code)
      .set(`B${r}`, x.item)
      .set(`C${r}`, x.kind)
      .set(`D${r}`, x.bin)
      .set(`E${r}`, x.count, { ...whole, cl: { rgb: '#2F46B0' } })
      .set(`F${r}`, x.reorder, whole)
      .set(`G${r}`, `=IF(E${r}<F${r},F${r}-E${r},"")`, { ...whole, ...bold })
      .set(`H${r}`, counted, { ...date, ...inset })
      .set(`I${r}`, by[Math.floor(random() * by.length)]!);
    const remark = REMARKS[x.code];
    if (remark) s.set(`J${r}`, remark, soft);
  });
  s.table(`A4:J${last}`, 'Stock', ['Code', 'Item', 'Kind', 'Bin', 'Counted', 'Reorder at', 'Short', 'Last count', 'By', 'Remarks']);
  s.freeze(4, 2);
  s.note(`F${first + 1}`, 'Raised from 30 after the October weekend when we had to borrow. RO', 60);
  s.when(`G${first}:G${last}`, `=N(G${first})>0`, RED);
  s.when(`H${first}:H${last}`, `=H${first}<DATE(2026,12,1)`, AMBER);
  s.check(`C${first}:C${last}`, { type: 'list', formula1: "='By kind'!$A$5:$A$14", error: 'Use 1 of the kinds on the By kind sheet.' });
  s.check(`E${first}:F${last}`, { type: 'whole', operator: 'greaterThanOrEqual', formula1: '0', error: 'Whole pieces only, 0 or more.' });

  const k = book.sheet('kinds', 'By kind', 40, 10);
  k.widths([116, 72, 88, 88, 100, 28, 230]);
  k.set('A1', 'By kind', title).height(1, 28);
  k.set('A2', 'Worked out from the Count sheet', soft);
  k.row('A4', ['Kind', 'Lines', 'Pieces', 'Lines short', 'Pieces short'], head).style('B4:E4', right);
  const kinds = ['Fixture', 'Cable', 'Adapter', 'Rigging', 'Accessory', 'Lamp', 'Consumable', 'Control', 'Power', 'Repair part'];
  kinds.forEach((kind, i) => {
    const r = i + 5;
    k.set(`A${r}`, kind)
      .set(`B${r}`, `=COUNTIF(StockKind,A${r})`)
      .set(`C${r}`, `=SUMIF(StockKind,A${r},StockCounted)`)
      .set(`D${r}`, `=COUNTIFS(StockKind,A${r},StockShort,">0")`)
      .set(`E${r}`, `=SUMIF(StockKind,A${r},StockShort)`)
      .style(`B${r}:E${r}`, whole)
      .style(`A${r}:E${r}`, under);
  });
  k.set('A15', 'All');
  for (const c of 'BCDE') k.set(`${c}15`, `=SUM(${c}5:${c}14)`, whole);
  k.style('A15:E15', total);
  k.set('A17', 'Oldest count', soft).set('C17', `=MIN(Count!H${first}:H${last})`, date);
  k.set('A18', 'Counted before December', soft).set('C18', `=COUNTIF(Count!H${first}:H${last},"<"&DATE(2026,12,1))`, format('0" lines"'));
  k.style('C17:C18', { ht: 3 });
  k.set('G4', 'Buying', bold);
  k.set('G5', 'Order cable with the January truss', soft);
  k.set('G6', 'Lamps: wait for the 1/15 price list', soft);
  k.set('G7', 'Dee wants more gaff. Dee always wants more gaff.', soft);
  k.widths([116, 72, 100, 88, 100, 28, 320]);

  book
    .name('StockKind', `Count!$C$${first}:$C$${last}`)
    .name('StockCounted', `Count!$E$${first}:$E$${last}`)
    .name('StockShort', `Count!$G$${first}:$G$${last}`);
  return { snapshot: book.build(), formulas: {}, stamps: [] };
}
