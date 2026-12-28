import { OfficePackage } from './package';
import { readWorkbook, type ReadOptions } from './read';
import type { OpenedFile } from './types';
import { FileRefusedError, Zip } from './zip';

export { writeWorkbook, type WriteInput, type WriteResult } from './write';
export { FileRefusedError } from './zip';
export type * from './types';

export type FileLimits = {
  maxFileBytes: number;
  maxUnzippedBytes: number;
  maxCells: number;
  maxMerges: number;
};

/** Says what a file is from its first bytes, before anything is unpacked. */
export function checkFile(
  bytes: Uint8Array,
  fileName: string,
  limits: FileLimits
): void {
  if (bytes.length > limits.maxFileBytes)
    throw new FileRefusedError(
      'too-large',
      `This file is ${(bytes.length / 1_000_000).toFixed(1)} MB. The limit is ${Math.round(limits.maxFileBytes / 1_000_000)} MB. Large pictures are often the cause; compress them in Excel and try again.`
    );
  if (/\.(xlsm|xlsb|xltm)$/i.test(fileName))
    throw new FileRefusedError(
      'macro-file',
      `${/xlsb$/i.test(fileName) ? 'Binary .xlsb files can’t be opened here.' : 'Files with macros can’t be opened here, because macros would be lost.'} In Excel, choose Save As, pick Excel Workbook (.xlsx), and open that copy.`
    );
  const isCompound =
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0;
  if (isCompound) {
    // Files with a password are wrapped in the old container format.
    const name = 'EncryptedPackage';
    const found = findUtf16(bytes, name);
    throw found
      ? new FileRefusedError(
          'password',
          'This file is locked with a password. Remove the password in Excel (File, Info, Protect Workbook), save it, and open it again.'
        )
      : new FileRefusedError(
          'legacy-xls',
          'This is an .xls file from Excel 2003 or earlier. Open it in Excel, choose Save As, pick Excel Workbook (.xlsx), and open that copy.'
        );
  }
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b)
    throw new FileRefusedError(
      'not-a-workbook',
      'This isn’t an Excel workbook. Choose a file that ends in .xlsx or .csv.'
    );
}

function findUtf16(bytes: Uint8Array, text: string): boolean {
  const limit = Math.min(bytes.length, 4_000_000) - text.length * 2;
  outer: for (let i = 0; i < limit; i += 2) {
    for (let k = 0; k < text.length; k++)
      if (bytes[i + k * 2] !== text.charCodeAt(k) || bytes[i + k * 2 + 1])
        continue outer;
    return true;
  }
  return false;
}

export function openWorkbook(
  bytes: Uint8Array,
  options: Omit<ReadOptions, 'limits'> & { limits: FileLimits }
): OpenedFile {
  checkFile(bytes, `${options.name}.xlsx`, options.limits);
  const pack = new OfficePackage(
    Zip.open(bytes, { maxUnzippedBytes: options.limits.maxUnzippedBytes })
  );
  if (!pack.has('[Content_Types].xml'))
    throw new FileRefusedError(
      'not-a-workbook',
      'This isn’t an Excel workbook. Choose a file that ends in .xlsx or .csv.'
    );
  return readWorkbook(pack, options);
}
