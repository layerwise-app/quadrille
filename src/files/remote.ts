import {
  finishSave,
  finishWorkbook,
  startSave,
  startWorkbook
} from '~/server/functions';
import { cleanDoc } from '~/workbook/clean';
import { unpackDoc, type StoredWorkbook } from '~/workbook/doc';
import type { Stamp } from '~/workbook/stamps';
import type { Arrival } from './local-store';
import { download, send } from './transfer';

/** Workbooks in a workspace: contents go straight to storage, compressed. */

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

/**
 * Uploads a workbook that this browser made. Null when the workspace has it
 * already, from a try whose answer got lost.
 */
export async function sendArrival(
  arrival: Arrival
): Promise<{ made: { name: string } | null }> {
  const { id, workspaceId, folderId, name, doc, original } = arrival;
  const { stamps } = await unpackDoc(doc);
  const started = await startWorkbook({
    data: {
      id,
      workspaceId,
      size: doc.length,
      originalSize: original?.length ?? null
    }
  });
  if (started.made) return { made: started.made };
  await Promise.all([
    send(started.doc, doc),
    started.original && original ? send(started.original, original) : null
  ]);
  await finishWorkbook({
    data: {
      id,
      workspaceId,
      folderId,
      name,
      docUpload: started.doc.id,
      originalUpload: started.original?.id ?? null,
      stamps: stamps.map((stamp) => ({ ...stamp, approverId: undefined }))
    }
  });
  return { made: null };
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
