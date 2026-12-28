import { toNumber, type SheetFunction } from './types';

/** Excel counts days from December 31, 1899; day 7 was a Saturday. */
const isWeekend = (day: number) => day % 7 < 2;

const WORKDAYSLEFT: SheetFunction = {
  name: 'WORKDAYSLEFT',
  description:
    'Counts the weekdays from tomorrow through a date. It’s 0 on the day itself and negative once the date has passed.',
  arguments: [
    { name: 'date', description: 'The day to count to', example: 'B4' }
  ],
  volatile: true,
  run([date], { today }) {
    const target = Math.floor(toNumber(date));
    const step = target >= today ? 1 : -1;
    let days = 0;
    // Whole weeks hold 5 weekdays each, so only the rest is counted.
    const weeks = Math.trunc((target - today) / 7);
    for (let day = today + weeks * 7; day !== target; day += step)
      if (!isWeekend(step > 0 ? day + 1 : day)) days += step;
    return weeks * 5 + days;
  }
};

export default WORKDAYSLEFT;
