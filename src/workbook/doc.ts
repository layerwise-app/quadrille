import type { StructuralOp } from '~/xlsx/refs';
import type { FileReport, Snapshot } from '~/xlsx/types';
import type { Stamp } from './stamps';

/** A formula whose result here isn't what Excel saved. */
export type Difference = {
  sheetId: string;
  row: number;
  column: number;
  formula: string;
  saved: string;
  here: string;
};

/** Everything about a workbook except the file it came from. */
export type WorkbookDoc = {
  version: 1;
  snapshot: Snapshot;
  /** Rows and columns added, removed, or moved since the file was opened */
  ops: StructuralOp[];
  /** What the receipt says; null for a workbook made here */
  report: FileReport | null;
  fileName: string | null;
  differences: Difference[];
  /** Whether formulas were already compared with Excel's results */
  checked: boolean;
  activeSheet: string;
  /** Stamps of a workbook that isn't in a workspace */
  stamps: Stamp[];
};

export type StoredWorkbook = { doc: WorkbookDoc; original: Uint8Array | null };

const MAX_UNPACKED = 250_000_000;

async function pump(
  bytes: Uint8Array,
  stream: { readable: ReadableStream; writable: WritableStream },
  limit = Infinity
): Promise<Uint8Array> {
  const writer = stream.writable.getWriter();
  // Errors surface on the reading side; this keeps them from being unhandled.
  void writer.write(bytes).then(
    () => writer.close(),
    () => {}
  );
  const reader = stream.readable.getReader() as ReadableStreamDefaultReader<Uint8Array>;
  const chunks: Uint8Array[] = [];
  let size = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.length;
    if (size > limit) {
      await reader.cancel();
      throw new Error('This workbook is too large to open.');
    }
    chunks.push(value);
  }
  const out = new Uint8Array(size);
  let at = 0;
  for (const chunk of chunks) {
    out.set(chunk, at);
    at += chunk.length;
  }
  return out;
}

export async function packDoc(doc: WorkbookDoc): Promise<Uint8Array> {
  const bytes = new TextEncoder().encode(JSON.stringify(doc));
  return pump(bytes, new CompressionStream('gzip'));
}

export async function unpackDoc(bytes: Uint8Array): Promise<WorkbookDoc> {
  const raw = await pump(bytes, new DecompressionStream('gzip'), MAX_UNPACKED);
  const doc = JSON.parse(new TextDecoder().decode(raw)) as WorkbookDoc;
  if (doc.version !== 1 || !doc.snapshot?.sheetOrder?.length)
    throw new Error('This workbook was saved in a form this version can’t read.');
  return doc;
}

export function newWorkbook(name: string, font: string, size: number): WorkbookDoc {
  const id = 'sheet-1';
  return {
    version: 1,
    ops: [],
    report: null,
    fileName: null,
    differences: [],
    checked: true,
    activeSheet: id,
    stamps: [],
    snapshot: {
      id: `wb-${crypto.randomUUID()}`,
      name,
      appVersion: '1.7.0',
      locale: 'enUS',
      styles: {},
      sheetOrder: [id],
      sheets: {
        [id]: {
          id,
          name: 'Sheet1',
          rowCount: 1000,
          columnCount: 26,
          defaultColumnWidth: 80,
          defaultRowHeight: 20,
          defaultStyle: { ff: font, fs: size },
          cellData: {},
          rowData: {},
          columnData: {}
        }
      },
      resources: []
    }
  };
}
