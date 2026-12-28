import { openDB, type DBSchema, type IDBPDatabase } from 'idb';
import {
  packDoc,
  unpackDoc,
  type StoredWorkbook,
  type WorkbookDoc
} from '~/workbook/doc';

/**
 * Workbooks kept in this browser. Nothing here is sent anywhere; signing up
 * asks before each upload.
 */
export type LocalWorkbook = {
  id: string;
  name: string;
  createdAt: number;
  updatedAt: number;
  size: number;
  /** Compressed WorkbookDoc */
  doc: Uint8Array;
  original: Uint8Array | null;
};
export type LocalSummary = Omit<LocalWorkbook, 'doc' | 'original'>;

/** Changes to a saved workbook that didn't reach the server yet. */
export type PendingSave = {
  workbookId: string;
  revision: number;
  changedAt: number;
  /** The pen this was written with, so a closed tab can go on later */
  penToken?: string | null;
  doc: Uint8Array;
};

interface Schema extends DBSchema {
  workbooks: { key: string; value: LocalWorkbook };
  summaries: { key: string; value: LocalSummary };
  pending: { key: string; value: PendingSave };
}

let database: Promise<IDBPDatabase<Schema>> | null = null;
const open = () =>
  (database ??= openDB<Schema>('quadrille', 1, {
    upgrade(db) {
      db.createObjectStore('workbooks', { keyPath: 'id' });
      db.createObjectStore('summaries', { keyPath: 'id' });
      db.createObjectStore('pending', { keyPath: 'workbookId' });
    }
  }));

export async function listLocal(): Promise<LocalSummary[]> {
  const all = await (await open()).getAll('summaries');
  return all.sort((a, b) => b.updatedAt - a.updatedAt);
}

export async function saveLocal(
  id: string,
  name: string,
  doc: WorkbookDoc,
  original?: Uint8Array | null
): Promise<void> {
  const packed = await packDoc(doc);
  const db = await open();
  const tx = db.transaction(['workbooks', 'summaries'], 'readwrite');
  const before = await tx.objectStore('workbooks').get(id);
  const kept = original === undefined ? (before?.original ?? null) : original;
  const summary: LocalSummary = {
    id,
    name,
    createdAt: before?.createdAt ?? Date.now(),
    updatedAt: Date.now(),
    size: packed.length + (kept?.length ?? 0)
  };
  await tx.objectStore('workbooks').put({ ...summary, doc: packed, original: kept });
  await tx.objectStore('summaries').put(summary);
  await tx.done;
}

export async function loadLocal(
  id: string
): Promise<(StoredWorkbook & LocalSummary) | null> {
  const found = await (await open()).get('workbooks', id);
  if (!found) return null;
  return { ...found, doc: await unpackDoc(found.doc) };
}

export async function loadLocalRaw(id: string) {
  return (await open()).get('workbooks', id);
}

export async function removeLocal(id: string): Promise<void> {
  const db = await open();
  const tx = db.transaction(['workbooks', 'summaries'], 'readwrite');
  await tx.objectStore('workbooks').delete(id);
  await tx.objectStore('summaries').delete(id);
  await tx.done;
}

export async function setPending(save: PendingSave): Promise<void> {
  await (await open()).put('pending', save);
}
export async function getPending(id: string) {
  return (await open()).get('pending', id);
}
export async function clearPending(id: string): Promise<void> {
  await (await open()).delete('pending', id);
}

/** Asks the browser not to clear these workbooks when it needs space. */
export async function keepStorage(): Promise<void> {
  if (await navigator.storage?.persisted?.()) return;
  await navigator.storage?.persist?.();
}
