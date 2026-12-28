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
