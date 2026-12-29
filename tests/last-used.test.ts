import { beforeEach, expect, it, vi } from 'vitest';
import { forgetUsed, LAST_USED, lastUsed, setLastUsed } from '~/files/last-used';
import { isBlankAddress } from '~/files/new-workbook';

const kept = new Map<string, string>();
beforeEach(() => {
  kept.clear();
  vi.stubGlobal('localStorage', {
    getItem: (key: string) => kept.get(key) ?? null,
    setItem: (key: string, value: string) => void kept.set(key, value)
  });
});

it('remembers the workbook used last and the place in it', () => {
  expect(lastUsed()).toBeNull();
  const view = { sheetId: 's', startRow: 4, startColumn: 1, endRow: 6, endColumn: 2, top: 3, left: 0 };
  setLastUsed({ id: 'a', view });
  expect(lastUsed()).toEqual({ id: 'a', view });
});

it('puts nothing in the place of a workbook that was removed', () => {
  setLastUsed({ id: 'a' });
  forgetUsed('b');
  expect(lastUsed()?.id).toBe('a');
  forgetUsed('a');
  // Not null: that would open the newest of the others.
  expect(lastUsed()).toEqual({ id: '' });
});

it('starts empty when what was kept can’t be read', () => {
  for (const broken of ['{', '7', '{"id":3}', 'null']) {
    kept.set(LAST_USED, broken);
    expect(lastUsed()).toBeNull();
  }
  vi.stubGlobal('localStorage', undefined);
  expect(lastUsed()).toBeNull();
  expect(() => setLastUsed({ id: 'a' })).not.toThrow();
});

it('knows where an empty workbook is', () => {
  expect(['/', '/sheet/new', '/sheet/abc', '/dashboard'].map(isBlankAddress)).toEqual([true, true, false, false]);
});
