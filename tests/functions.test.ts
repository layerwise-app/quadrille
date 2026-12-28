import { describe, expect, it } from 'vitest';
import { functions } from '~/functions';
import STAMPED from '~/functions/stamped';
import TIERPRICE from '~/functions/tierprice';
import WORKDAYSLEFT from '~/functions/workdaysleft';

const context = { today: 46384, isStamped: () => false };

describe('functions of your own', () => {
  it('have what the formula bar shows', () => {
    for (const f of functions) {
      expect(f.name).toMatch(/^[A-Z][A-Z0-9]+$/);
      expect(f.description.length).toBeGreaterThan(20);
      for (const a of f.arguments) expect(a.name && a.description && a.example).toBeTruthy();
    }
    expect(new Set(functions.map((f) => f.name)).size).toBe(functions.length);
  });

  it('TIERPRICE finds the price for a quantity', () => {
    const table = [['From', 'Price'], [1, 18], [10, 16], [25, 13.5], [null, null]];
    const price = (n: number | string) => TIERPRICE.run([n, table], context);
    expect([price(1), price(9), price(10), price(24), price(300)]).toEqual([18, 18, 16, 16, 13.5]);
    expect(() => price(0)).toThrow('#N/A');
    expect(() => price('many')).toThrow('#VALUE!');
  });

  it('WORKDAYSLEFT counts weekdays, both ways', () => {
    // December 28, 2026, is a Monday.
    expect(new Date(Date.UTC(1899, 11, 30) + 46384 * 86_400_000).toUTCString()).toContain('Mon, 28 Dec 2026');
    const left = (days: number) => WORKDAYSLEFT.run([46384 + days], context);
    expect([left(0), left(1), left(4), left(5), left(6), left(7), left(14)]).toEqual([0, 1, 4, 4, 4, 5, 10]);
    for (let days = -20; days < 20; days++) {
      let expected = 0;
      const step = days < 0 ? -1 : 1;
      for (let d = 0; d !== days; d += step) {
        const weekday = new Date(Date.UTC(1899, 11, 30) + (46384 + (step > 0 ? d + 1 : d)) * 86_400_000).getUTCDay();
        if (weekday % 6) expected += step;
      }
      expect(left(days)).toBe(expected);
    }
  });

  it('STAMPED asks about the address', () => {
    const asked: string[] = [];
    const isStamped = (address: string) => asked.push(address) > 0;
    expect(STAMPED.run(['Budget!B4:G12'], { ...context, isStamped })).toBe(true);
    expect(asked).toEqual(['Budget!B4:G12']);
    expect(STAMPED.run(['Budget!B4'], context)).toBe(false);
  });
});
