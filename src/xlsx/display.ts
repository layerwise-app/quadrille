import { dateFromSerial, format, isDateFormat } from 'numfmt';
import type { Plain } from './cells';
import type { CellStyle } from './types';

/** A value the way the sheet shows it, such as May 14, 2026 or $1,250.00. */
export function showValue(value: Plain, style?: CellStyle): string {
  if (value.type === '') return '';
  if (value.type === 'b') return value.value ? 'TRUE' : 'FALSE';
  if (value.type === 's') return String(value.value);
  const pattern = style?.n?.pattern;
  if (!pattern || /^general$/i.test(pattern)) {
    const n = Number(value.value);
    return Number.isInteger(n) ? String(n) : String(Number(n.toPrecision(11)));
  }
  try {
    return format(pattern, Number(value.value)).trim();
  } catch {
    return String(value.value);
  }
}

export const showFormula = (formula: string) =>
  formula.startsWith('=') ? formula : `=${formula}`;

/** The calendar day of a date cell, or null for anything else. */
export function dayOf(value: Plain, style?: CellStyle) {
  const pattern = style?.n?.pattern;
  if (value.type !== 'n' || !pattern || !isDateFormat(pattern)) return null;
  const [year, month, day] = dateFromSerial(Number(value.value)) ?? [];
  return year && month && day ? { year, month, day } : null;
}
