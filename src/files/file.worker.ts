/// <reference lib="webworker" />
import { openCsv, writeCsv } from '~/xlsx/csv';
import { FileRefusedError, openWorkbook, writeWorkbook } from '~/xlsx';
import type { FileLimits } from '~/xlsx';
import type { Layout } from '~/xlsx/read';
import type { WriteInput } from '~/xlsx/write';

export type Request =
  | {
      type: 'open';
      bytes: Uint8Array;
      fileName: string;
      limits: FileLimits;
    }
  | { type: 'write'; input: WriteInput; onlyChanges: boolean }
  | { type: 'csv'; input: WriteInput; sheetId: string; guard: boolean };

export type Reply =
  | { type: 'layout'; layout: Layout }
  | { type: 'progress'; done: number; label: string }
  | { type: 'done'; json: Uint8Array; bytes?: Uint8Array }
  | { type: 'refused'; reason: string; message: string }
  | { type: 'failed'; message: string };

const scope = self as unknown as DedicatedWorkerGlobalScope;
const send = (reply: Reply, transfer: Transferable[] = []) =>
  scope.postMessage(reply, transfer);

const encode = (value: unknown) =>
  new TextEncoder().encode(JSON.stringify(value));

scope.onmessage = ({ data }: MessageEvent<Request>) => {
  try {
    if (data.type === 'open') {
      const name = data.fileName.replace(/\.[^.]*$/, '') || 'Workbook';
      const isCsv = /\.(csv|tsv|txt)$/i.test(data.fileName);
      if (isCsv && data.bytes.length > data.limits.maxFileBytes)
        throw new FileRefusedError(
          'too-large',
          `This file is ${(data.bytes.length / 1_000_000).toFixed(1)} MB. The limit is ${Math.round(data.limits.maxFileBytes / 1_000_000)} MB.`
        );
      const opened = isCsv
        ? openCsv(data.bytes, { name, maxCells: data.limits.maxCells })
        : openWorkbook(data.bytes, {
            name,
            limits: data.limits,
            onLayout: (layout) => send({ type: 'layout', layout }),
            onProgress: (done, label) => send({ type: 'progress', done, label })
          });
      const json = encode(opened);
      send({ type: 'done', json }, [json.buffer]);
    } else if (data.type === 'write') {
      const { bytes, ...rest } = writeWorkbook(data.input);
      const json = encode(rest);
      send(
        { type: 'done', json, ...(data.onlyChanges ? {} : { bytes }) },
        data.onlyChanges ? [json.buffer] : [json.buffer, bytes.buffer]
      );
    } else {
      const text = writeCsv(data.input.snapshot, data.sheetId, {
        guard: data.guard
      });
      const json = encode({});
      const bytes = new TextEncoder().encode(text);
      send({ type: 'done', json, bytes }, [json.buffer, bytes.buffer]);
    }
  } catch (error) {
    if (error instanceof FileRefusedError)
      send({ type: 'refused', reason: error.reason, message: error.message });
    else {
      console.error(error);
      send({
        type: 'failed',
        message: error instanceof Error ? error.message : String(error)
      });
    }
  }
};
