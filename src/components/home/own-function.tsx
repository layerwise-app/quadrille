import { useEffect, useState } from 'react';
import { Input } from '~/components/ui/field';
import WORKDAYSLEFT from '~/functions/workdaysleft';
import source from '~/functions/workdaysleft.ts?raw';

const DAY = 86_400_000;
/** Excel counts days from December 30, 1899, for every date after February 1900. */
const toSerial = (iso: string) => Date.parse(`${iso}T00:00:00Z`) / DAY + 25_569;
const isoDay = (date: Date) =>
  [date.getFullYear(), date.getMonth() + 1, date.getDate()]
    .map((n) => String(n).padStart(2, '0'))
    .join('-');

/** A function from the project's own folder: its file, and its result. */
export function OwnFunction() {
  const [today, setToday] = useState('');
  const [date, setDate] = useState('');
  useEffect(() => {
    const now = new Date();
    setToday(isoDay(now));
    setDate(isoDay(new Date(now.getFullYear(), now.getMonth() + 3, now.getDate())));
  }, []);
  const result =
    today && date
      ? WORKDAYSLEFT.run([toSerial(date)], {
          today: toSerial(today),
          isStamped: () => false
        })
      : null;
  return (
    <div className='border border-line-strong bg-paper'>
      <div className='flex flex-wrap items-center gap-x-3 gap-y-2 border-b border-line-strong bg-desk px-4 py-3 text-sm'>
        <span className='text-soft italic' aria-hidden>
          fx
        </span>
        <span>=WORKDAYSLEFT(</span>
        <Input
          type='date'
          aria-label='Date to count to'
          value={date}
          onChange={(event) => setDate(event.target.value)}
          className='h-8 w-40'
        />
        <span>)</span>
        <output className='ml-auto text-base font-semibold'>
          {typeof result === 'number' ? result.toLocaleString('en-US') : ''}
        </output>
      </div>
      <figure>
        <figcaption className='border-b px-4 py-2 text-[13px] text-soft'>
          src/functions/workdaysleft.ts
        </figcaption>
        <pre
          tabIndex={0}
          aria-label='The function’s code'
          className='max-h-80 overflow-auto px-4 py-3 font-mono text-[12.5px] leading-5 focus-visible:outline-offset-[-2px]'
        >
          {source.trim()}
        </pre>
      </figure>
    </div>
  );
}
