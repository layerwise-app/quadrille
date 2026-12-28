import { getAuthSession } from '~/lib/auth.functions';
import { newOwnId } from '~/lib/ids';
import { renameWorkbook, takePen } from '~/server/functions';
import { packDoc, unpackDoc, type WorkbookDoc } from '~/workbook/doc';
import {
  arrivalToLocal,
  changeArrival,
  clearPending,
  finishArrival,
  getArrival,
  getPending,
  keepStorage,
  listArrivals,
  loadLocalRaw,
  localToArrival,
  putArrival,
  type Arrival
} from './local-store';
import { sendArrival, sendSave } from './remote';
import { isOffline } from './transfer';

/**
 * Workbooks on their way to a workspace. The editor shows them at once from
 * this browser, and they're uploaded behind it. Until the workspace has the
 * whole workbook, it stays in IndexedDB, so a closed tab, a lost connection,
 * or a full storage never costs any work: the next page of the same person
 * goes on with the upload.
 */
export type ArrivalState = {
  id: string;
  userId: string;
  workspaceId: string;
  folderId: string | null;
  name: string;
  updatedAt: number;
  /** When the workspace had it */
  arrivedAt: number | null;
  status:
    | 'saving'
    | 'offline'
    /** Tried again later; the message says what's wrong. */
    | 'failed'
    /** In the workspace. `changed` says that a save is still to be sent. */
    | 'done'
    /** The person can't add to the workspace any more, or chose to stop. */
    | 'kept-here';
  message: string | null;
  changed: boolean;
};

type Entry = {
  state: ArrivalState;
  /** Resolves to true when IndexedDB has it, false when only this page does. */
  stored: Promise<boolean>;
  isStored: boolean;
  /** Only used when IndexedDB doesn't work */
  here: Arrival | null;
  running: boolean;
  wake: () => void;
};

const entries = new Map<string, Entry>();
const listeners = new Set<() => void>();
let shown: ArrivalState[] = [];

function publish(entry: Entry, change: Partial<ArrivalState> = {}): void {
  entry.state = { ...entry.state, ...change };
  shown = [...entries.values()].map((e) => e.state);
  for (const listener of listeners) listener();
}

export function subscribeArrivals(listener: () => void): () => void {
  listeners.add(listener);
  return () => void listeners.delete(listener);
}
/** Every workbook this page knows about, also those that have arrived. */
export const arrivals = (): ArrivalState[] => shown;
export const arrivalState = (id: string) => entries.get(id)?.state;

export const isWaiting = (state: ArrivalState | undefined) =>
  !!state && state.status !== 'done' && state.status !== 'kept-here';

/** Held by the page that has the workbook open while it's uploaded */
export const openLock = (id: string) => `quadrille-open-${id}`;

/** Whether closing the page now would lose the workbook. */
export const isOnlyInThisPage = (id: string): boolean => {
  const entry = entries.get(id);
  return !!entry && isWaiting(entry.state) && !entry.isStored;
};

function enter(arrival: Omit<Arrival, 'doc' | 'original'>): Entry {
  const { id, userId, workspaceId, folderId, name, updatedAt } = arrival;
  const entry: Entry = {
    state: {
      id,
      userId,
      workspaceId,
      folderId,
      name,
      updatedAt,
      arrivedAt: null,
      status: 'saving',
      message: null,
      changed: false
    },
    stored: Promise.resolve(true),
    isStored: true,
    here: null,
    running: false,
    wake: () => {}
  };
  entries.set(id, entry);
  publish(entry);
  return entry;
}

export type NewArrival = {
  userId: string;
  workspaceId: string;
  folderId: string | null;
  name: string;
  doc: WorkbookDoc;
  original: Uint8Array | null;
};

/** The workspace takes these IDs because they start with the workbook's. */
const ownStamps = (id: string, doc: WorkbookDoc) => {
  doc.stamps = doc.stamps.map((stamp, i) => ({ ...stamp, id: `${id}-${i}` }));
};

/** Keeps a workbook here, starts its upload, and returns its ID at once. */
export async function arrive({ doc, original, ...input }: NewArrival): Promise<string> {
  const id = await newOwnId(input.userId);
  ownStamps(id, doc);
  const now = Date.now();
  const facts = { ...input, id, changes: 0, createdAt: now, updatedAt: now };
  const entry = enter(facts);
  entry.isStored = false;
  // The doc is written out before this returns, so edits can start.
  const packed = packDoc(doc);
  entry.stored = packed.then(async (bytes) => {
    const arrival = { ...facts, name: entry.state.name, doc: bytes, original };
    try {
      await putArrival(arrival);
      entry.isStored = true;
      void keepStorage().catch(() => {});
      return true;
    } catch (error) {
      console.error(error);
      entry.here = arrival;
      return false;
    }
  });
  void entry.stored.then(() => run(id));
  return id;
}

/** Moves a workbook from this browser's own to a workspace. */
export async function arriveFromLocal(
  localId: string,
  target: { userId: string; workspaceId: string }
): Promise<string> {
  const book = await loadLocalRaw(localId);
  if (!book) throw new Error('This workbook isn’t in this browser any more.');
  const id = await newOwnId(target.userId);
  const doc = await unpackDoc(book.doc);
  ownStamps(id, doc);
  const arrival: Arrival = {
    ...target,
    id,
    folderId: null,
    name: book.name,
    changes: 0,
    createdAt: book.createdAt,
    updatedAt: book.updatedAt,
    doc: doc.stamps.length ? await packDoc(doc) : book.doc,
    original: book.original
  };
  await localToArrival(localId, arrival);
  enter(arrival);
  void run(id);
  return id;
}

/** Goes on with what an earlier page didn't finish. */
export async function resumeArrivals(userId: string): Promise<void> {
  for (const arrival of await listArrivals(userId)) {
    if (!entries.has(arrival.id)) enter(arrival);
    void run(arrival.id);
  }
}

/** A workbook that's still here, with the newest changes. */
export async function findArrival(
  id: string,
  userId: string
): Promise<Arrival | null> {
  const entry = entries.get(id);
  if (entry && !isWaiting(entry.state)) return null;
  if (entry) await entry.stored;
  const found = entry?.here ?? (await getArrival(id).catch(() => undefined));
  if (!found || found.userId !== userId) return null;
  if (!entry) enter(found);
  void run(id);
  return found;
}

/** Keeps a change. False when the workspace has the workbook already. */
export async function updateArrival(
  id: string,
  change: { doc?: Uint8Array; name?: string }
): Promise<boolean> {
  const entry = entries.get(id);
  if (!entry || !isWaiting(entry.state)) return false;
  if (change.name) publish(entry, { name: change.name });
  await entry.stored;
  if (entry.here) {
    entry.here = {
      ...entry.here,
      ...change,
      changes: entry.here.changes + (change.doc ? 1 : 0),
      updatedAt: Date.now()
    };
    return true;
  }
  const after = await changeArrival(id, change);
  if (after) publish(entry, { updatedAt: after.updatedAt });
  return !!after;
}

/** Stops trying; the workbook becomes one of this browser's own. */
export async function keepHere(id: string): Promise<void> {
  const entry = entries.get(id);
  if (!entry) return;
  if (entry.here) {
    // This throws when the browser still has no space; nothing changes then.
    await putArrival(entry.here);
    entry.here = null;
  }
  await arrivalToLocal(id);
  publish(entry, { status: 'kept-here' });
  entry.wake();
}

// Uploading -----------------------------------------------------------------

const NO_ACCESS =
  /^This doesn’t exist, or you don’t have access|^You can look at this workbook but not change it/;
const MINUTE = 60_000;
/** Seconds between tries: quick at first, then once a minute */
const pauseAfter = (tries: number, offline: boolean) =>
  Math.min((offline ? 3000 : 10_000) * 2 ** tries, offline ? MINUTE : 5 * MINUTE);

/** 1 page at a time sends a workbook; another one waits and takes over. */
const alone = (id: string, work: () => Promise<void>): Promise<void> =>
  typeof navigator !== 'undefined' && navigator.locks
    ? navigator.locks.request(`quadrille-arrival-${id}`, work).then(() => {})
    : work();

async function run(id: string): Promise<void> {
  const entry = entries.get(id);
  if (!entry || entry.running || !isWaiting(entry.state)) return;
  entry.running = true;
  try {
    await alone(id, () => upload(id, entry));
  } finally {
    entry.running = false;
  }
}

async function upload(id: string, entry: Entry): Promise<void> {
  for (let tries = 0; isWaiting(entry.state); tries++) {
    try {
      const arrival = entry.here ?? (await getArrival(id));
      if (!arrival) {
        // Another page sent it, or kept it here.
        const local = await loadLocalRaw(id).catch(() => undefined);
        return publish(
          entry,
          local ? { status: 'kept-here' } : { status: 'done', arrivedAt: Date.now() }
        );
      }
      const { made } = await sendArrival(arrival);
      let name = made?.name ?? arrival.name;
      const rename = async () => {
        if (name === entry.state.name) return;
        await renameWorkbook({ data: { id, name: entry.state.name } });
        name = entry.state.name;
      };
      await rename();
      // An earlier try may have sent older contents, so they're saved again.
      const sent = made ? null : arrival.changes;
      const changed = entry.here
        ? entry.here.changes !== sent
        : await finishArrival(id, sent);
      entry.here = null;
      publish(entry, {
        status: 'done',
        arrivedAt: Date.now(),
        message: null,
        changed
      });
      // Somebody may have typed a name in the last moment.
      await rename().catch(console.error);
      if (changed) await sendRest(id).catch(console.error);
      return;
    } catch (error) {
      if (!isWaiting(entry.state)) return;
      const message = error instanceof Error ? error.message : '';
      if (NO_ACCESS.test(message)) {
        const session = await getAuthSession().catch(() => null);
        // Another person signed in; this waits until its owner is back.
        if (session && session.user.id !== entry.state.userId)
          return void entries.delete(id);
        try {
          return await keepHere(id);
        } catch (failure) {
          console.error(failure);
        }
      }
      const offline = isOffline(error);
      if (!offline) console.error(error);
      publish(entry, {
        status: offline ? 'offline' : 'failed',
        message: offline ? null : message || 'The upload didn’t work.'
      });
      await pause(entry, pauseAfter(tries, offline));
      if (isWaiting(entry.state)) publish(entry, { status: 'saving', message: null });
    }
  }
}

/**
 * An open editor saves what was changed during the upload. When it was closed
 * in the meantime, this does; should it fail, the next visit sends it.
 */
async function sendRest(id: string): Promise<void> {
  const send = async () => {
    const pending = await getPending(id);
    if (!pending) return;
    const { stamps } = await unpackDoc(pending.doc);
    const { token } = await takePen({ data: { id, penToken: null } });
    await sendSave(id, pending.doc, stamps, {
      penToken: token,
      revision: pending.revision,
      removedStamps: []
    });
    await clearPending(id);
  };
  if (typeof navigator !== 'undefined' && navigator.locks)
    await navigator.locks
      .request(openLock(id), { signal: AbortSignal.timeout(1000) }, send)
      .catch((error: unknown) => {
        // The editor is open and sends it.
        if (!(error instanceof DOMException)) throw error;
      });
}

/** Waits, or goes on at once when the connection is back. */
function pause(entry: Entry, ms: number): Promise<void> {
  return new Promise((resolve) => {
    const done = () => {
      clearTimeout(timer);
      globalThis.removeEventListener?.('online', done);
      resolve();
    };
    const timer = setTimeout(done, ms);
    globalThis.addEventListener?.('online', done);
    entry.wake = done;
  });
}

/** Tries again now. */
export const retryArrival = (id: string) => entries.get(id)?.wake();

/** Resolves when the workspace has the workbook. */
export function whenArrived(id: string): Promise<void> {
  return new Promise((resolve, reject) => {
    const check = () => {
      const state = arrivalState(id);
      if (state?.status === 'saving') return;
      stop();
      if (!state || state.status === 'done') resolve();
      else
        reject(
          new Error('This workbook isn’t in the workspace yet. Try again when it says Saved.')
        );
    };
    const stop = subscribeArrivals(check);
    check();
  });
}
