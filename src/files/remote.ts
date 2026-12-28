import { uploadToStorage } from '~/lib/storage';
import {
  finishSave,
  finishWorkbook,
  startSave,
  startWorkbook
} from '~/server/functions';
import { cleanDoc } from '~/workbook/clean';
import {
  packDoc,
  unpackDoc,
  type StoredWorkbook,
  type WorkbookDoc
} from '~/workbook/doc';
import type { Stamp } from '~/workbook/stamps';

/** Workbooks in a workspace: contents go straight to storage, compressed. */

/** The connection failed, so it's worth trying again. */
export class OfflineError extends Error {}

export const isOffline = (error: unknown) =>
  error instanceof OfflineError ||
  !navigator.onLine ||
  // What browsers throw when a request never got an answer
  error instanceof TypeError ||
  (error instanceof DOMException && error.name === 'TimeoutError');

export const download = (url: string): Promise<Uint8Array> =>
  again(async () => {
    const response = await fetch(url, {
      credentials: 'same-origin',
      signal: AbortSignal.timeout(90_000)
    });
    if (response.status >= 500) throw new OfflineError();
    if (!response.ok) throw new Error('This workbook couldn’t be read.');
    return new Uint8Array(await response.arrayBuffer());
  });

/** A stalled connection never fails by itself: 8 seconds, plus 20 KB a second. */
const patience = (bytes: number) => AbortSignal.timeout(8000 + bytes / 20);

const RETRY_AFTER = [300, 1000, 2500];

/** Runs a request again when the connection broke; safe for GET and PUT. */
async function again<T>(run: () => Promise<T>): Promise<T> {
  for (let tries = 0; ; tries++) {
    try {
      return await run();
    } catch (error) {
      const pause = RETRY_AFTER[tries];
      if (!isOffline(error) || !navigator.onLine || pause === undefined)
        throw error;
      await new Promise((resolve) => setTimeout(resolve, pause));
    }
  }
}

const send = (
  upload: { url: string; headers: Record<string, string> },
  bytes: Uint8Array
) =>
  again(() =>
    uploadToStorage(
      upload,
      new Blob([bytes as BlobPart], { type: 'application/octet-stream' }),
      patience(bytes.length)
    )
  );

/** Reads contents from a member's or a shared address. */
export async function readContents(
  url: (part: 'doc' | 'original') => string,
  hasOriginal: boolean
): Promise<StoredWorkbook> {
  const [doc, original] = await Promise.all([
    download(url('doc')).then(unpackDoc),
    hasOriginal ? download(url('original')) : null
  ]);
  return { doc: cleanDoc(doc), original };
}

export const memberUrl =
  (id: string, version?: string) => (part: 'doc' | 'original') =>
    `/api/workbooks/${id}?part=${part}${version && part === 'doc' ? `&version=${version}` : ''}`;
export const sharedUrl = (token: string) => (part: 'doc' | 'original') =>
  `/api/shared/${token}?part=${part}`;

/** Puts a workbook into a workspace and returns its ID there. */
export async function addToWorkspace(
  workspaceId: string,
  folderId: string | null,
  name: string,
  doc: WorkbookDoc | Uint8Array,
  original: Uint8Array | null
): Promise<string> {
  const packed = doc instanceof Uint8Array ? doc : await packDoc(doc);
  const stamps =
    doc instanceof Uint8Array ? (await unpackDoc(doc)).stamps : doc.stamps;
  const started = await startWorkbook({
    data: {
      workspaceId,
      size: packed.length,
      originalSize: original?.length ?? null
    }
  });
  await Promise.all([
    send(started.doc, packed),
    started.original && original ? send(started.original, original) : null
  ]);
  const { id } = await finishWorkbook({
    data: {
      workspaceId,
      folderId,
      name,
      docUpload: started.doc.id,
      originalUpload: started.original?.id ?? null,
      stamps: stamps.map((stamp) => ({ ...stamp, approverId: undefined }))
    }
  });
  return id;
}

export async function sendSave(
  id: string,
  packed: Uint8Array,
  stamps: Stamp[],
  state: {
    penToken: string | null;
    revision: number;
    removedStamps: string[];
  }
) {
  const upload = await startSave({ data: { id, size: packed.length } });
  await send(upload, packed);
  return finishSave({
    data: {
      id,
      upload: upload.id,
      ...state,
      places: stamps.map(({ id: stampId, sheetId, range }) => ({
        id: stampId,
        sheetId,
        range: {
          startRow: range.startRow,
          endRow: range.endRow,
          startColumn: range.startColumn,
          endColumn: range.endColumn
        }
      })),
      versionName: null
    }
  });
}
