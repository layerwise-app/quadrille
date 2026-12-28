import { zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { config } from '~/quadrille.config';
import { checkFile, openWorkbook } from '~/xlsx';
import { file } from './helpers/package';

const { limits } = config;
const reasonOf = (run: () => unknown) => {
  try {
    run();
  } catch (error) {
    return error as { reason: string; message: string };
  }
  throw new Error('It was opened.');
};
const open = (bytes: Uint8Array, name = 'Test') => reasonOf(() => openWorkbook(bytes, { name, limits }));

describe('refused files', () => {
  it('stops at the size limit and says what it is', () => {
    const big = new Uint8Array(limits.maxFileBytes + 1);
    big.set(file('workshop'));
    expect(open(big)).toMatchObject({ reason: 'too-large', message: expect.stringContaining('The limit is 15 MB') });
  });

  it('stops a zip bomb from its directory, before unpacking anything', () => {
    const bomb = zipSync({ '[Content_Types].xml': new Uint8Array(10), 'xl/worksheets/sheet1.xml': new Uint8Array(1000) }, { level: 9 });
    // Says it holds 3 GB: the size in the central directory is what counts.
    const view = new DataView(bomb.buffer, bomb.byteOffset);
    for (let i = 0; i < bomb.length - 4; i++)
      if (view.getUint32(i, true) === 0x02014b50) view.setUint32(i + 24, 1_500_000_000, true);
    const began = performance.now();
    expect(open(bomb).reason).toBe('zip-bomb');
    expect(performance.now() - began).toBeLessThan(100);
  });

  it('stops a part that unpacks to more than it said', () => {
    const bomb = file('workshop');
    const view = new DataView(bomb.buffer, bomb.byteOffset);
    for (let i = 0; i < bomb.length - 4; i++)
      if (view.getUint32(i, true) === 0x02014b50) view.setUint32(i + 24, 50, true);
    expect(open(bomb).reason).toBe('zip-bomb');
  });

  it('counts filled cells and merged ranges', () => {
    expect(reasonOf(() => openWorkbook(file('workshop'), { name: 'a', limits: { ...limits, maxCells: 20 } })).message).toMatch(/cells/);
    expect(reasonOf(() => openWorkbook(file('workshop'), { name: 'a', limits: { ...limits, maxMerges: 0 } })).message).toMatch(/merged/);
  });

  it('says what to do with old, locked, and macro files', () => {
    const old = new Uint8Array(600);
    old.set([0xd0, 0xcf, 0x11, 0xe0]);
    expect(open(old)).toMatchObject({ reason: 'legacy-xls', message: expect.stringContaining('Save As') });
    const locked = old.slice();
    [...'EncryptedPackage'].forEach((c, i) => (locked[100 + i * 2] = c.charCodeAt(0)));
    expect(open(locked)).toMatchObject({ reason: 'password', message: expect.stringContaining('password') });
    expect(reasonOf(() => checkFile(file('workshop'), 'Prices.xlsm', limits)).reason).toBe('macro-file');
    expect(open(new TextEncoder().encode('Hello, this is text.')).reason).toBe('not-a-workbook');
  });
});
