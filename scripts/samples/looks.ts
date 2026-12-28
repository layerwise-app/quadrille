import type { CellStyle } from '~/xlsx/types';
import { side } from './builder';

const INK = '#1B2446';
export const bold: CellStyle = { bl: 1 };
export const soft: CellStyle = { cl: { rgb: '#5A6285' } };
export const right: CellStyle = { ht: 3 };
export const center: CellStyle = { ht: 2 };
/** 1 step of Excel's indent, to keep text off the numbers before it */
export const inset: CellStyle = { ht: 1, pd: { l: 9 } };
export const wrap: CellStyle = { tb: 3, vt: 1 };
export const middle: CellStyle = { vt: 2 };
export const title: CellStyle = { bl: 1, fs: 16, cl: { rgb: INK } };
export const head: CellStyle = {
  bl: 1,
  cl: { rgb: INK },
  bg: { rgb: '#E3E8F6' },
  vt: 2,
  bd: { b: side('#6C78B5') }
};
export const top: CellStyle = { bd: { t: side('#6C78B5') } };
export const under: CellStyle = { bd: { b: side() } };
/** A line above and a double line below, as bookkeepers close a column. */
export const total: CellStyle = {
  bl: 1,
  bd: { t: side('#1B2446'), b: side('#1B2446', 7) }
};
export const entry: CellStyle = { cl: { rgb: '#2F46B0' } };
export const format = (pattern: string): CellStyle => ({ n: { pattern } });
export const money = format('#,##0.00');
export const dollars = format('"$"#,##0.00');
export const whole = format('#,##0;[Red]-#,##0;0');
export const percent = format('0%');
export const date = format('mmm d, yyyy');
export const shortDay = format('ddd, mmm d');
export const clock = format('h:mm AM/PM');
export const RED: CellStyle = { cl: { rgb: '#A3262F' }, bg: { rgb: '#FBE3E4' } };
export const AMBER: CellStyle = { bg: { rgb: '#FFF1CC' } };
