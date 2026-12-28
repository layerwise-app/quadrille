import STAMPED from './stamped';
import TIERPRICE from './tierprice';
import type { SheetFunction } from './types';
import WORKDAYSLEFT from './workdaysleft';

/** Every function of your own. The formula bar suggests them as you type. */
export const functions: SheetFunction[] = [TIERPRICE, WORKDAYSLEFT, STAMPED];

export const functionNames = functions.map((f) => f.name);
