import type { Range } from '~/xlsx/refs';
import { cleanName } from '~/workbook/clean';
import { Refusal } from './context';

/** Checks for what a browser sends. Anything unexpected is refused. */
type Check<T> = (value: unknown) => T;

const wrong = () => new Refusal('Something in this request isn’t right.');

export const id: Check<string> = (value) => {
  if (typeof value !== 'string' || !/^[\w-]{1,80}$/.test(value)) throw wrong();
  return value;
};

export const text =
  (max: number): Check<string> =>
  (value) => {
    if (typeof value !== 'string' || value.length > max) throw wrong();
    return value;
  };

/** A name people see: 1 line, no markup, never empty. */
export const name: Check<string> = (value) => {
  const clean = cleanName(text(2000)(value));
  if (!clean) throw new Refusal('Enter a name.');
  return clean;
};

export const email: Check<string> = (value) => {
  const clean = text(254)(value).trim().toLowerCase();
  if (!/^[^\s@<>"']+@[^\s@<>"']+\.[^\s@<>"']+$/.test(clean))
    throw new Refusal('Enter a full email address.');
  return clean;
};

export const whole =
  (max: number): Check<number> =>
  (value) => {
    if (!Number.isSafeInteger(value) || (value as number) < 0 || (value as number) > max)
      throw wrong();
    return value as number;
  };

export const bool: Check<boolean> = (value) => {
  if (typeof value !== 'boolean') throw wrong();
  return value;
};

export const oneOf =
  <const T extends string>(...options: T[]): Check<T> =>
  (value) => {
    if (!options.includes(value as T)) throw wrong();
    return value as T;
  };

export const maybe =
  <T>(check: Check<T>): Check<T | null> =>
  (value) =>
    value === null || value === undefined ? null : check(value);

export const list =
  <T>(check: Check<T>, max: number): Check<T[]> =>
  (value) => {
    if (!Array.isArray(value) || value.length > max) throw wrong();
    return value.map(check);
  };

export const shape =
  <T extends Record<string, unknown>>(checks: {
    [K in keyof T]: Check<T[K]>;
  }): Check<T> =>
  (value) => {
    if (typeof value !== 'object' || value === null) throw wrong();
    return Object.fromEntries(
      Object.entries(checks).map(([key, check]) => [
        key,
        (check as Check<unknown>)((value as Record<string, unknown>)[key])
      ])
    ) as T;
  };

export const range: Check<Range> = (value) => {
  const read = shape({
    startRow: whole(1_048_575),
    endRow: whole(1_048_575),
    startColumn: whole(16_383),
    endColumn: whole(16_383)
  })(value);
  if (read.endRow < read.startRow || read.endColumn < read.startColumn)
    throw wrong();
  return read;
};
