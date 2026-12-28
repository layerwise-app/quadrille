import { isValidFormat } from 'numfmt';

/** Whether Excel can read a number format. */
export const isFormat = (pattern: string) =>
  pattern.length <= 255 && (/^general$/i.test(pattern) || isValidFormat(pattern));
