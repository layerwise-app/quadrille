import { useEffect, useMemo, useState } from 'react';
import { Button } from '~/components/ui/button';
import { longDate } from '~/lib/format';
import { fingerprint, stampState, type Stamp } from '~/workbook/stamps';
import type { Snapshot } from '~/xlsx/types';

const LINES = [
  { name: 'Rentals', value: 44210 },
  { name: 'Repairs', value: 6640 },
  { name: 'Crew', value: 20310 }
];
const TOTAL = { startRow: 3, endRow: 3, startColumn: 1, endColumn: 1 };
const FORMULA = '=SUM(B1:B3)';

const sheetOf = (values: number[]): Snapshot => ({
  id: 'home',
  name: 'October',
  styles: {},
  sheetOrder: ['october'],
  sheets: {
    october: {
      id: 'october',
      name: 'October',
      cellData: Object.fromEntries([
        ...values.map((v, r) => [r, { 0: { v: LINES[r]!.name }, 1: { v, t: 2 } }]),
        [
          TOTAL.startRow,
          { 1: { f: FORMULA, v: values.reduce((a, b) => a + b, 0), t: 2 } }
        ]
      ])
    }
  } as unknown as Snapshot['sheets']
});

const STATE = {
  waiting: { label: 'Needs approval', look: 'text-soft' },
  valid: { label: 'Approved', look: 'text-stamp' },
  outdated: { label: 'Out of date', look: 'text-stamp-old' }
} as const;

/** 4 cells and a stamp, with the same check the editor uses. */
export function StampDemo() {
  const [typed, setTyped] = useState(LINES.map((l) => String(l.value)));
  const [stamp, setStamp] = useState<Stamp | null>(null);
  const [ready, setReady] = useState(false);
  useEffect(() => setReady(true), []);
  const values = typed.map((t) => Number(t.replace(/[,\s$]/g, '')) || 0);
  const key = values.join();
  const snapshot = useMemo(() => sheetOf(key.split(',').map(Number)), [key]);
  const state = stamp ? stampState(stamp, snapshot) : 'waiting';
  const { label, look } = STATE[state];

  const approve = () =>
    setStamp({
      id: 'home',
      sheetId: 'october',
      range: TOTAL,
      approverId: null,
      approverName: '',
      requestedBy: '',
      requestedAt: Date.now(),
      stampedBy: 'You',
      stampedAt: Date.now(),
      fingerprint: fingerprint(snapshot, 'october', TOTAL)
    });

  return (
    <div className='grid gap-x-10 gap-y-6 sm:grid-cols-[minmax(0,24rem)_minmax(0,1fr)]'>
      <table className='w-full table-fixed border border-line-strong bg-paper text-sm'>
        <caption className='sr-only'>October income, with a total to approve</caption>
        <tbody>
          {LINES.map((line, i) => (
            <tr key={line.name} className='h-9 border-b'>
              <th
                scope='row'
                className='w-1/2 border-r-[1.5px] border-r-margin px-3 text-left font-normal'
              >
                {line.name}
              </th>
              <td className='p-0'>
                <input
                  aria-label={`${line.name}, October`}
                  inputMode='numeric'
                  maxLength={9}
                  value={typed[i]}
                  onChange={(event) =>
                    setTyped((now) =>
                      now.map((t, j) => (j === i ? event.target.value : t))
                    )
                  }
                  className='h-9 w-full bg-transparent px-3 text-right text-pen hover:bg-wash focus-visible:outline-offset-[-2px]'
                />
              </td>
            </tr>
          ))}
          <tr className='h-10 border-t border-t-line-strong font-semibold'>
            <th
              scope='row'
              className='border-r-[1.5px] border-r-margin px-3 text-left font-semibold'
            >
              Total income
            </th>
            <td className='px-3 text-right'>
              {values.reduce((a, b) => a + b, 0).toLocaleString('en-US')}
            </td>
          </tr>
        </tbody>
      </table>
      <div className='flex flex-col items-start gap-4'>
        <div
          role='status'
          className={`stamp-mark min-w-52 px-4 py-2.5 text-sm ${look}`}
        >
          <p className='font-semibold'>{label}</p>
          <p>{stamp?.stampedAt ? `You, ${longDate(stamp.stampedAt)}` : 'Total income'}</p>
        </div>
        <Button
          variant={state === 'outdated' ? 'default' : 'outline'}
          disabled={!ready || state === 'valid'}
          onClick={approve}
        >
          {state === 'outdated' ? 'Stamp again' : 'Stamp the total'}
        </Button>
        <p className='max-w-[44ch] text-[13px] text-pretty text-soft'>
          {state === 'valid'
            ? 'Now change a number above the total.'
            : state === 'outdated'
              ? 'The total depends on a number that changed after it was stamped.'
              : 'Stamp the total, then change a number above it.'}
        </p>
      </div>
    </div>
  );
}
