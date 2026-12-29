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

/**
 * A workbook that belongs in a workspace and isn't there yet. The editor
 * shows it from here while it's uploaded.
 */
export type Arrival = {
  id: string;
  /** Only this person's pages send it. */
  userId: string;
  workspaceId: string;
  folderId: string | null;
  name: string;
  /** Goes up with each change, to tell what an upload left out */
  changes: number;
  createdAt: number;
  updatedAt: number;
  doc: Uint8Array;
  original: Uint8Array | null;
};

interface Schema extends DBSchema {
  workbooks: { key: string; value: LocalWorkbook };
  summaries: { key: string; value: LocalSummary };
  pending: { key: string; value: PendingSave };
  arrivals: { key: string; value: Arrival };
}

let database: Promise<IDBPDatabase<Schema>> | null = null;
const open = () =>
  (database ??= openDB<Schema>('quadrille', 2, {
    upgrade(db, from) {
      if (from < 1) {
        db.createObjectStore('workbooks', { keyPath: 'id' });
        db.createObjectStore('summaries', { keyPath: 'id' });
        db.createObjectStore('pending', { keyPath: 'workbookId' });
      }
      if (from < 2) db.createObjectStore('arrivals', { keyPath: 'id' });
    },
    // A newer page needs the database; this one opens it again when asked.
    blocking(_current, _blocked, event) {
      (event.target as IDBDatabase).close();
      database = null;
    },
    terminated() {
      database = null;
    }
  }).catch((error: unknown) => {
    database = null;
    throw error;
  }));

export async function listLocal(): Promise<LocalSummary[]> {
  const all = await (await open()).getAll('summaries');
  return all.sort((a, b) => b.updatedAt - a.updatedAt);
}

/** Saves that are being written, so that nobody reads the copy before them */
const writing = new Map<string, Promise<void>>();
/** Removed here; an editor that's closing must not bring them back. */
const removed = new Set<string>();

export function saveLocal(
  ...what: Parameters<typeof writeLocal>
): Promise<void> {
  const [id] = what;
  if (removed.has(id)) return Promise.resolve();
  const write = writeLocal(...what).finally(() => {
    if (writing.get(id) === write) writing.delete(id);
  });
  writing.set(id, write);
  return write;
}

async function writeLocal(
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
  await writing.get(id)?.catch(() => {});
  const found = await (await open()).get('workbooks', id);
  if (!found) return null;
  return { ...found, doc: await unpackDoc(found.doc) };
}

export async function loadLocalRaw(id: string) {
  return (await open()).get('workbooks', id);
}

export async function removeLocal(id: string): Promise<void> {
  removed.add(id);
  await writing.get(id)?.catch(() => {});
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

// Workbooks on their way to a workspace --------------------------------------

export async function listArrivals(userId: string): Promise<Arrival[]> {
  const all = await (await open()).getAll('arrivals');
  return all.filter((a) => a.userId === userId);
}
export async function getArrival(id: string) {
  return (await open()).get('arrivals', id);
}
export async function putArrival(arrival: Arrival): Promise<void> {
  await (await open()).put('arrivals', arrival);
}

/** Changes a workbook that's still here; false when it's in the workspace. */
export async function changeArrival(
  id: string,
  change: { doc?: Uint8Array; name?: string }
): Promise<Arrival | null> {
  const tx = (await open()).transaction('arrivals', 'readwrite');
  const before = await tx.store.get(id);
  const after = before && {
    ...before,
    ...change,
    changes: before.changes + (change.doc ? 1 : 0),
    updatedAt: Date.now()
  };
  if (after) await tx.store.put(after);
  await tx.done;
  return after ?? null;
}

/**
 * The workspace has the workbook. Changes made after the upload started
 * become a save that is still to be sent. Returns whether there are any.
 */
export async function finishArrival(
  id: string,
  sent: number | null
): Promise<boolean> {
  const tx = (await open()).transaction(['arrivals', 'pending'], 'readwrite');
  const arrival = await tx.objectStore('arrivals').get(id);
  const changed = !!arrival && arrival.changes !== sent;
  if (changed)
    await tx.objectStore('pending').put({
      workbookId: id,
      revision: 1,
      changedAt: arrival.updatedAt,
      penToken: null,
      doc: arrival.doc
    });
  await tx.objectStore('arrivals').delete(id);
  await tx.done;
  return changed;
}

const summaryOf = (
  book: Omit<LocalWorkbook, 'size'>
): LocalSummary => ({
  id: book.id,
  name: book.name,
  createdAt: book.createdAt,
  updatedAt: book.updatedAt,
  size: book.doc.length + (book.original?.length ?? 0)
});

/** From this browser's own workbooks to those that are uploaded, in 1 step. */
export async function localToArrival(
  localId: string,
  arrival: Arrival
): Promise<void> {
  const tx = (await open()).transaction(
    ['workbooks', 'summaries', 'arrivals'],
    'readwrite'
  );
  await tx.objectStore('arrivals').put(arrival);
  await tx.objectStore('workbooks').delete(localId);
  await tx.objectStore('summaries').delete(localId);
  await tx.done;
}

/** Back to this browser's own workbooks, under the same ID. */
export async function arrivalToLocal(id: string): Promise<void> {
  const tx = (await open()).transaction(
    ['workbooks', 'summaries', 'arrivals'],
    'readwrite'
  );
  const found = await tx.objectStore('arrivals').get(id);
  if (found) {
    const { name, createdAt, updatedAt, doc, original } = found;
    const book = { id, name, createdAt, updatedAt, doc, original };
    const summary = summaryOf(book);
    await tx.objectStore('workbooks').put({ ...summary, doc, original });
    await tx.objectStore('summaries').put(summary);
    await tx.objectStore('arrivals').delete(id);
  }
  await tx.done;
}

/** Asks the browser not to clear these workbooks when it needs space. */
export async function keepStorage(): Promise<void> {
  if (await navigator.storage?.persisted?.()) return;
  await navigator.storage?.persist?.();
}
