import 'fake-indexeddb/auto';
import { beforeEach, expect, it, vi } from 'vitest';
import { keepInWorkspace } from '~/files/keep';
import { listLocal, loadLocal, removeLocal, saveLocal } from '~/files/local-store';
import { newWorkbook, unpackDoc } from '~/workbook/doc';

// The upload itself is passed in, so the server isn't needed.
vi.mock('~/server/functions', () => ({}));

const doc = (value: string) => {
  const made = newWorkbook('Quote', 'Calibri', 11);
  made.snapshot.sheets[made.snapshot.sheetOrder[0]!]!.cellData = { 0: { 0: { v: value, t: 1 } } };
  return made;
};
const valueIn = (d: ReturnType<typeof doc>) => d.snapshot.sheets[d.snapshot.sheetOrder[0]!]!.cellData[0]![0]!.v;

beforeEach(async () => {
  for (const { id } of await listLocal()) await removeLocal(id);
  await saveLocal('a', 'Quote', doc('first'), new Uint8Array([1, 2, 3]));
  await saveLocal('b', 'Stock', doc('second'), null);
});

it('uploads only the chosen workbook, whole, and then removes it here', async () => {
  const sent: unknown[] = [];
  const id = await keepInWorkspace('a', 'ws-1', async (workspace, folder, name, packed, original) => {
    sent.push([workspace, folder, name, valueIn(await unpackDoc(packed as Uint8Array)), [...original!]]);
    return 'server-id';
  });
  expect(id).toBe('server-id');
  expect(sent).toEqual([['ws-1', null, 'Quote', 'first', [1, 2, 3]]]);
  expect((await listLocal()).map((b) => b.id)).toEqual(['b']);
});

it('keeps the workbook in the browser when the upload fails', async () => {
  await expect(keepInWorkspace('a', 'ws-1', () => Promise.reject(new TypeError('offline')))).rejects.toThrow();
  const kept = await loadLocal('a');
  expect(valueIn(kept!.doc)).toBe('first');
  expect([...kept!.original!]).toEqual([1, 2, 3]);
  expect(await listLocal()).toHaveLength(2);
});

it('saves changes without losing the file they came from', async () => {
  await saveLocal('a', 'Quote 2', doc('changed'));
  const kept = await loadLocal('a');
  expect(kept).toMatchObject({ name: 'Quote 2' });
  expect(valueIn(kept!.doc)).toBe('changed');
  expect([...kept!.original!]).toEqual([1, 2, 3]);
});
