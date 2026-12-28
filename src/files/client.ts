import { config } from '~/quadrille.config';
import type { Change, OpenedFile } from '~/xlsx/types';
import type { CsvReport } from '~/xlsx/csv';
import type { Layout } from '~/xlsx/read';
import type { WriteInput, WriteResult } from '~/xlsx/write';
import type { Reply, Request } from './file.worker';

/** A file that can't be opened, with a sentence about what to do. */
export class RefusedFile extends Error {
  constructor(
    readonly reason: string,
    message: string
  ) {
    super(message);
  }
}

export type OpenHandlers = {
  onLayout?: (layout: Layout) => void;
  onProgress?: (done: number, label: string) => void;
  signal?: AbortSignal;
};

function run(
  request: Request,
  transfer: Transferable[],
  handlers: OpenHandlers = {}
): Promise<{ json: Uint8Array; bytes?: Uint8Array }> {
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL('./file.worker.ts', import.meta.url), {
      type: 'module'
    });
    const stop = () => {
      worker.terminate();
      handlers.signal?.removeEventListener('abort', cancel);
    };
    const cancel = () => {
      stop();
      reject(new DOMException('Canceled', 'AbortError'));
    };
    if (handlers.signal?.aborted) return cancel();
    handlers.signal?.addEventListener('abort', cancel);
    worker.onerror = (event) => {
      stop();
      reject(new Error(event.message || 'This file couldn’t be read.'));
    };
    worker.onmessage = ({ data }: MessageEvent<Reply>) => {
      if (data.type === 'layout') handlers.onLayout?.(data.layout);
      else if (data.type === 'progress')
        handlers.onProgress?.(data.done, data.label);
      else {
        stop();
        if (data.type === 'done') resolve(data);
        else if (data.type === 'refused')
          reject(new RefusedFile(data.reason, data.message));
        else
          reject(
            new RefusedFile(
              'damaged',
              'Something in this file couldn’t be read. Open it in Excel, save a new copy, and try that one.'
            )
          );
      }
    };
    worker.postMessage(request, transfer);
  });
}

const decode = <T>(json: Uint8Array) =>
  JSON.parse(new TextDecoder().decode(json)) as T;

/** Reads a file in a worker, so the page stays usable. */
export async function openFile(
  bytes: Uint8Array,
  fileName: string,
  handlers: OpenHandlers = {}
): Promise<OpenedFile & { csv?: CsvReport }> {
  const { json } = await run(
    { type: 'open', bytes, fileName, limits: config.limits },
    [],
    handlers
  );
  return decode(json);
}

export async function listChanges(
  input: WriteInput
): Promise<Omit<WriteResult, 'bytes'>> {
  const { json } = await run({ type: 'write', input, onlyChanges: true }, []);
  return decode(json);
}

export async function buildFile(input: WriteInput): Promise<{
  bytes: Uint8Array;
  changes: Change[];
}> {
  const { json, bytes } = await run(
    { type: 'write', input, onlyChanges: false },
    []
  );
  return { ...decode<{ changes: Change[] }>(json), bytes: bytes! };
}

export async function buildCsv(
  input: WriteInput,
  sheetId: string,
  guard: boolean
): Promise<Uint8Array> {
  const { bytes } = await run({ type: 'csv', input, sheetId, guard }, []);
  return bytes!;
}

export function saveAs(bytes: Uint8Array, name: string, type: string): void {
  const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type }));
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30_000);
}

export const XLSX_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
