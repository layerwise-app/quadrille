import { day, time, WorkbookBuilder } from './builder';
import { bold, clock, entry, format, head, inset, RED, shortDay, soft, title, under } from './looks';

const CREW: [string, string, string][] = [
  ['Pat', 'Crew chief', '(937) 555-0118'],
  ['Jonah', 'Electrician', '(937) 555-0163'],
  ['Simone', 'Moving lights, programmer', '(937) 555-0127'],
  ['Ruben', 'Shop lead, repairs', '(937) 555-0190'],
  ['Dee', 'Warehouse', '(937) 555-0135'],
  ['Ty', 'Driver', '(937) 555-0171'],
  ['Tasha', 'Rental desk', '(937) 555-0142'],
  ['Mags', 'Owner', '(937) 555-0101'],
  ['Leon', 'Owner, books', '(937) 555-0102']
];

/** Date, start, end, job, place, 4 people, van, remarks */
type Job = [string, number, number, string, string, (string | null)[], string | null, string?];
const WEEKS: [string, Job[]][] = [
  ['2027-01-11', [
    ['2027-01-11', 8, 12, 'Shop: prep winter truss order', 'Webster St', ['Dee', 'Ruben'], null],
    ['2027-01-12', 7, 15, 'Regional sales meeting, load-in', 'Convention hall B', ['Pat', 'Jonah', 'Ty'], 'Van 1'],
    ['2027-01-13', 17, 23, 'Regional sales meeting, strike', 'Convention hall B', ['Pat', 'Jonah', 'Ty'], 'Van 1', 'Dock closes at 11 SHARP'],
    ['2027-01-14', 9, 17, 'High school, rig check', 'Belmont', ['Ruben', 'Jonah'], 'Van 2'],
    ['2027-01-16', 10, 22, 'Wedding, uplights', 'The Old Mill', ['Simone', 'Dee'], 'Van 2', 'bride wants "not purple"']
  ]],
  ['2027-01-18', [
    ['2027-01-19', 8, 18, 'Winter dance, load-in', 'Loft Theatre', ['Pat', 'Simone', 'Jonah', 'Ty'], 'Van 1'],
    ['2027-01-20', 13, 22, 'Winter dance, focus', 'Loft Theatre', ['Simone', 'Jonah'], null],
    ['2027-01-20', 18, 23, 'Jazz club, swap 6 PARs', '5th Street', ['Jonah'], 'Van 2', 'Jonah says he can do both. He can’t.'],
    ['2027-01-22', 9, 12, 'Deliver 40 stage pin cables', 'Springfield', ['Ty'], 'Van 1'],
    ['2027-01-24', 21, 24, 'Winter dance, strike', 'Loft Theatre', ['Pat', 'Dee', 'Ty'], 'Van 1']
  ]],
  ['2027-01-25', [
    ['2027-01-26', 7, 17, 'Auto show, truss and motors', 'Convention hall A', ['Pat', 'Jonah', 'Ruben', 'Dee'], 'Van 1'],
    ['2027-01-27', 7, 19, 'Auto show, fixtures', 'Convention hall A', ['Pat', 'Simone', 'Jonah', 'Dee'], 'Van 1'],
    ['2027-01-27', 14, 18, 'Church, replace dimmer module', 'Kettering', ['Ruben'], 'Van 1', 'needs the ladder too'],
    ['2027-01-28', 9, 13, 'Auto show, programming', 'Convention hall A', ['Simone'], null],
    ['2027-01-31', 16, 23.5, 'Auto show, strike', 'Convention hall A', ['Pat', 'Jonah', 'Ruben', 'Ty'], 'Van 1', 'All hands. Pizza is on Leon']
  ]],
  ['2027-02-01', [
    ['2027-02-02', 9, 16, 'Shop: count and test auto show return', 'Webster St', ['Dee', 'Ruben'], null],
    ['2027-02-03', 8, 14, 'Community theater, hang', 'Troy', ['Jonah', 'Ty'], 'Van 2'],
    ['2027-02-04', 12, 20, 'Community theater, focus', 'Troy', ['Jonah', 'Simone'], 'Van 2'],
    ['2027-02-05', 10, 11.5, 'Site visit, Our Town', 'Huffman St', ['Pat', 'Tasha'], null, 'measure side door!!'],
    ['2027-02-06', 11, 23, 'Winter gala, uplights and stage', 'Arcade', ['Pat', 'Dee', 'Simone'], 'Van 1']
  ]],
  ['2027-02-08', [
    ['2027-02-09', 8, 17, 'Opera workshop, load-in', 'Small hall', ['Pat', 'Jonah', 'Ty'], 'Van 1'],
    ['2027-02-10', 10, 18, 'Opera workshop, focus', 'Small hall', ['Simone', 'Jonah'], null],
    ['2027-02-11', 8, 12, 'Repair pickup, 14 moving spots', 'Cincinnati', ['Ty'], 'Van 1', 'traffic. leave by 6:30'],
    ['2027-02-13', 15, 23, 'Valentine dinner dance', 'Elks', ['Dee', 'Simone'], 'Van 2'],
    ['2027-02-13', 19, 23.5, 'Opera workshop, strike', 'Small hall', ['Pat', 'Jonah', 'Dee', 'Ty'], 'Van 1', 'Dee: which one??']
  ]],
  ['2027-02-15', [
    ['2027-02-16', 9, 15, 'Shop: pull Our Town order', 'Webster St', ['Dee', 'Ruben', 'Ty'], null, 'Q-2718'],
    ['2027-02-17', 8, 16, 'College, install 12 LED cycs', 'Yellow Springs', ['Jonah', 'Ruben'], 'Van 2'],
    ['2027-02-18', 8, 13, 'College, finish install', 'Yellow Springs', ['Jonah', null], 'Van 2', 'need 1 more person'],
    ['2027-02-19', 13, 17, 'Demo day, moving wash', 'Webster St', ['Simone', 'Mags'], null],
    ['2027-02-20', 6, 14, 'Marathon expo, power', 'Fairgrounds', ['Pat', 'Ty', 'Jonah'], 'Van 1', '6 AM. sorry']
  ]]
];

export function crewSchedule() {
  const book = new WorkbookBuilder('Crew schedule');
  const s = book.sheet('schedule', 'Schedule', 80, 16);
  s.widths([92, 80, 80, 254, 132, 64, 64, 64, 64, 60, 54, 76, 236]);
  s.set('A1', 'Crew schedule', title).height(1, 28);
  s.set('A2', 'January 11 to February 21, 2027. Call Pat before you swap with somebody.', soft);
  s.row('A4', ['Date', 'Call', 'Out', 'Job', 'Where', 'Crew 1', 'Crew 2', 'Crew 3', 'Crew 4', 'Van', 'Clash', 'Days left', 'Remarks'], head).height(4, 24).style('B4:C4', { ht: 3 }).style('L4', { ht: 3 }).style('D4', inset).style('M4', inset);
  const first = 5;
  const last = first + WEEKS.reduce((n, [, jobs]) => n + jobs.length + 1, 0) - 1;
  const span = (c: string) => `$${c}$${first}:$${c}$${last}`;
  const same = `${span('A')},$A#,${span('B')},"<"&$C#,${span('C')},">"&$B#`;
  /** How often a person or van is needed at the same time, this job included */
  const needed = (cell: string, columns: string[]) =>
    columns.map((c) => `COUNTIFS(${same},${span(c)},${cell})`).join('+');
  const people = ['F', 'G', 'H', 'I'];
  const formulas: Record<string, string> = {};
  let r = first;
  for (const [monday, jobs] of WEEKS) {
    s.set(`A${r}`, day(monday), { ...format('"Week of "mmmm d'), ...bold, bg: { rgb: '#EEF1FA' }, ht: 1 })
      .merge(`A${r}:M${r}`)
      .style(`A${r}:M${r}`, { bg: { rgb: '#EEF1FA' } });
    r++;
    for (const [on, from, to, job, where, crew, van, remark] of jobs) {
      const n = (text: string) => text.replaceAll('#', String(r));
      s.set(`A${r}`, day(on), { ...shortDay, ht: 1 })
        .set(`B${r}`, time(from), clock)
        // Midnight belongs to the same evening
        .set(`C${r}`, time(to) === 1 ? time(23, 59) : time(to), clock)
        .set(`D${r}`, job, inset)
        .set(`E${r}`, where);
      crew.forEach((who, i) => who && s.set(`${people[i]}${r}`, who, entry));
      if (van) s.set(`J${r}`, van, entry);
      const clashes = [
        ...people.map((c) => `(${c}${r}<>"")*(${n(needed(`$${c}#`, people))}>1)`),
        `(J${r}<>"")*(${n(needed('$J#', ['J']))}>1)`
      ];
      s.set(`K${r}`, `=IF(${clashes.join('+')}>0,"Yes","")`, { ...bold, ht: 2 });
      formulas[`L${r}`] = `=WORKDAYSLEFT(A${r})`;
      s.style(`L${r}`, { ...format('0;"done";"today"'), ht: 3 });
      if (remark) s.set(`M${r}`, remark, { ...soft, ...inset });
      s.style(`A${r}:M${r}`, under);
      r++;
    }
  }
  s.freeze(4, 1);
  const mark = (columns: string[], target: string[], range: string) =>
    s.when(range, `=AND(${columns[0]}${first}<>"",$B${first}<>"",${needed(`${columns[0]}${first}`, target).replaceAll('#', String(first))}>1)`, { ...RED, ...bold });
  mark(['F'], people, `F${first}:I${last}`);
  mark(['J'], ['J'], `J${first}:J${last}`);
  s.when(`K${first}:K${last}`, `=K${first}="Yes"`, { cl: { rgb: '#A3262F' } });
  s.check(`F${first}:I${last}`, { type: 'list', formula1: '=Crew', errorTitle: 'Not on the crew', error: 'Pick a name from the People sheet.' });
  s.check(`J${first}:J${last}`, { type: 'list', formula1: 'Van 1,Van 2' });
  s.note(`I${r - 3}`, 'Mags said she might come. Do not count on it. PK', 60);
  s.set(`A${r + 1}`, '="Clashes to sort out: "&COUNTIF(' + `K${first}:K${last}` + ',"Yes")&" rows"', bold);

  const p = book.sheet('people', 'People', 40, 10);
  p.widths([84, 200, 124, 64, 72, 28, 280]);
  p.set('A1', 'People', title).height(1, 28);
  p.set('A2', 'Hours are for these 6 weeks', soft);
  p.row('A4', ['Name', 'Does', 'Phone', 'Jobs', 'Hours'], head).style('D4:E4', { ht: 3 });
  CREW.forEach(([name, does, phone], i) => {
    const row = i + 5;
    p.set(`A${row}`, name, bold)
      .set(`B${row}`, does)
      .set(`C${row}`, phone)
      .set(`D${row}`, `=COUNTIF(Schedule!$F$${first}:$I$${last},A${row})`)
      .set(
        `E${row}`,
        `=24*(${people.map((c) => `SUMIF(Schedule!${span(c)},A${row},Schedule!${span('C')})-SUMIF(Schedule!${span(c)},A${row},Schedule!${span('B')})`).join('+')})`,
        format('0.0')
      )
      .style(`A${row}:E${row}`, under);
  });
  p.when('E5:E13', '=E5>60', RED);
  p.note('E5', 'Over 60 and Leon wants to know about it.', 48);
  p.set('G5', 'Pat is out February 22 to 26. It’s on the wall calendar too.', soft);
  p.freeze(4, 1);
  book.name('Crew', "People!$A$5:$A$13");
  return { snapshot: book.build(), formulas: { schedule: formulas }, stamps: [] };
}
