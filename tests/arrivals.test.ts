import 'fake-indexeddb/auto';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { Me } from '~/server/context';
import { newOwnId } from '~/lib/ids';
import { newWorkbook, unpackDoc, type WorkbookDoc } from '~/workbook/doc';
import * as workbooks from '~/server/workbooks';
import * as workspaces from '~/server/workspaces';
import { join, twoWorkspaces } from './helpers/steps';

/** The browser's part against the real rules, with a connection that breaks. */
let world: Awaited<ReturnType<typeof twoWorkspaces>>;
let me: Me;
/** Runs before the named step; throwing here is a request that never arrived. */
let before: Record<string, () => void | Promise<void>> = {};
/** Runs after it; throwing here is an answer that got lost. */
let after: Record<string, () => void | Promise<void>> = {};

const step = async <T>(name: string, run: () => Promise<T>): Promise<T> => {
  await before[name]?.();
  const answer = await run();
  await after[name]?.();
  return answer;
};
const once = (list: typeof before, name: string, error: Error) => {
  list[name] = () => {
    delete list[name];
    throw error;
  };
};
const lost = () => new TypeError('Failed to fetch');

vi.mock('~/lib/auth.functions', () => ({
  getAuthSession: async () => ({ user: me })
}));
vi.mock('~/server/functions', () => {
  const call =
    (name: 'startWorkbook' | 'finishWorkbook' | 'renameWorkbook' | 'takePen' | 'startSave' | 'finishSave') =>
    ({ data }: { data: never }) =>
      step(name, () => (workbooks[name] as (...a: unknown[]) => Promise<unknown>)(world.server.context, me, data));
  return Object.fromEntries(
    (['startWorkbook', 'finishWorkbook', 'renameWorkbook', 'takePen', 'startSave', 'finishSave'] as const).map(
      (name) => [name, call(name)]
    )
  );
});
vi.mock('~/files/transfer', async (original) => ({
  ...(await original<typeof import('~/files/transfer')>()),
  send: (upload: { url: string }, bytes: Uint8Array) =>
    step('send', async () =>
      world.server.put({ id: upload.url.split('/').at(-1)! }, bytes as never)
    )
}));

/** A new page: nothing in memory, the same IndexedDB. */
async function page() {
  vi.resetModules();
  const [a, store] = await Promise.all([
    import('~/files/arrivals'),
    import('~/files/local-store')
  ]);
  return { ...a, store };
}
type Page = Awaited<ReturnType<typeof page>>;

const doc = (value: string): WorkbookDoc => {
  const made = newWorkbook('Quote', 'Calibri', 11);
  made.snapshot.sheets['sheet-1']!.cellData = { 0: { 0: { v: value, t: 1 } } };
  return made;
};
const valueIn = async (bytes: unknown) =>
  (await unpackDoc(bytes as Uint8Array)).snapshot.sheets['sheet-1']!.cellData[0]![0]!.v;
const packed = async (value: string) => {
  const { packDoc } = await import('~/workbook/doc');
  return packDoc(doc(value));
};

const add = (p: Page, value = 'first', more: Partial<Parameters<Page['arrive']>[0]> = {}) =>
  p.arrive({
    userId: me.id,
    workspaceId: world.home,
    folderId: null,
    name: 'Quote',
    doc: doc(value),
    original: new Uint8Array([1, 2, 3]),
    ...more
  });
const until = (p: Page, id: string, status: string) =>
  vi.waitFor(() => expect(p.arrivalState(id)?.status).toBe(status), { timeout: 4000, interval: 5 });

async function stored(id: string) {
  const { server } = world;
  const key = async (part: 'doc' | 'original') =>
    server.files.get((await workbooks.contentKey(server.context, me.id, { id, part, versionId: null })).key);
  const info = await workbooks.readWorkbook(server.context, me, { id, penToken: null });
  return { ...info, value: await valueIn(await key('doc')), original: [...((await key('original')) as never as Uint8Array)] };
}
const names = async () =>
  (
    await workbooks.listWorkbooks(world.server.context, me, {
      workspaceId: world.home,
      view: 'all',
      folderId: null,
      search: 'Quote',
      sort: 'name',
      direction: 'asc',
      page: 0
    })
  ).rows.map((r) => r.name);

beforeEach(async () => {
  vi.stubGlobal('navigator', { onLine: true });
  vi.spyOn(console, 'error').mockImplementation(() => {});
  before = {};
  after = {};
  world = await twoWorkspaces();
  me = world.ana;
  const { store } = await page();
  for (const { id } of await store.listLocal()) await store.removeLocal(id);
  for (const { id } of await store.listArrivals(me.id)) await store.finishArrival(id, 0);
});

describe('a workbook on its way to a workspace', () => {
  it('is there before the upload, and leaves the browser after it', async () => {
    const p = await page();
    let release = () => {};
    const gate = new Promise<void>((resolve) => (release = resolve));
    before.send = () => gate;
    const id = await add(p);
    expect(p.arrivalState(id)).toMatchObject({ status: 'saving', name: 'Quote' });
    await vi.waitFor(async () => expect(await p.store.getArrival(id)).toBeDefined());
    expect(p.isOnlyInThisPage(id)).toBe(false);
    expect(await names()).toEqual([]);
    release();
    await until(p, id, 'done');
    expect(await stored(id)).toMatchObject({ name: 'Quote', value: 'first', original: [1, 2, 3], revision: 1 });
    expect(await p.store.getArrival(id)).toBeUndefined();
    expect(await p.store.getPending(id)).toBeUndefined();
  });

  it.each(['startWorkbook', 'send', 'finishWorkbook'])('is tried again when %s gets no answer', async (name) => {
    const p = await page();
    once(before, name, lost());
    const id = await add(p);
    await until(p, id, 'offline');
    expect(await valueIn((await p.store.getArrival(id))!.doc)).toBe('first');
    p.retryArrival(id);
    await until(p, id, 'done');
    expect(await stored(id)).toMatchObject({ value: 'first', original: [1, 2, 3] });
  });

  it('goes on after the tab was closed in the middle of the upload', async () => {
    const closed = await page();
    before.finishWorkbook = () => new Promise(() => {});
    const id = await add(closed);
    await vi.waitFor(async () => expect(await closed.store.getArrival(id)).toBeDefined());
    expect(await closed.updateArrival(id, { doc: await packed('typed before closing') })).toBe(true);
    await closed.updateArrival(id, { name: 'Quote 2' });
    before = {};
    // Without locks, as when the first page is gone
    const next = await page();
    await next.resumeArrivals(me.id);
    await until(next, id, 'done');
    expect(await stored(id)).toMatchObject({ value: 'typed before closing', name: 'Quote 2', original: [1, 2, 3] });
    expect(await names()).toEqual(['Quote 2']);
  });

  it('saves what was changed during the upload', async () => {
    const p = await page();
    before.finishWorkbook = async () => {
      delete before.finishWorkbook;
      const made = p.arrivals()[0]!.id;
      expect(await p.updateArrival(made, { doc: await packed('second'), name: 'Quote B' })).toBe(true);
    };
    const made = await add(p);
    await until(p, made, 'done');
    expect(p.arrivalState(made)).toMatchObject({ changed: true });
    const pending = await p.store.getPending(made);
    expect(pending).toMatchObject({ revision: 1 });
    expect(await valueIn(pending!.doc)).toBe('second');
    expect(await p.updateArrival(made, { doc: await packed('third') })).toBe(false);
    await vi.waitFor(async () => expect((await stored(made)).name).toBe('Quote B'));
  });

  it('is there once when only the answer got lost, with the newest contents kept', async () => {
    const p = await page();
    once(after, 'finishWorkbook', lost());
    const id = await add(p);
    await until(p, id, 'offline');
    await p.updateArrival(id, { doc: await packed('second') });
    p.retryArrival(id);
    await until(p, id, 'done');
    expect(await names()).toEqual(['Quote']);
    expect(p.arrivalState(id)!.changed).toBe(true);
    expect(await valueIn((await p.store.getPending(id))!.doc)).toBe('second');
  });

  it('says what’s wrong and keeps the workbook when the workspace is full', async () => {
    const p = await page();
    const full = 'The workspace’s storage is full. Delete workbooks from Trash and try again.';
    before.startWorkbook = () => {
      throw new Error(full);
    };
    const id = await add(p);
    await until(p, id, 'failed');
    expect(p.arrivalState(id)!.message).toBe(full);
    expect(await p.store.getArrival(id)).toBeDefined();
    await p.keepHere(id);
    expect(await valueIn((await p.store.loadLocalRaw(id))!.doc)).toBe('first');
    expect(await p.store.getArrival(id)).toBeUndefined();
  });

  it('becomes this browser’s own when the person can’t add to the workspace any more', async () => {
    const { server, ana, ben, home } = world;
    await join(server, ana, home, ben, 'editor');
    me = ben;
    await workspaces.changeMember(server.context, ana, { workspaceId: home, userId: ben.id, role: 'viewer', canApprove: false });
    const p = await page();
    const id = await add(p, 'mine');
    await until(p, id, 'kept-here');
    const kept = await p.store.loadLocal(id);
    expect(kept).toMatchObject({ name: 'Quote' });
    expect([...kept!.original!]).toEqual([1, 2, 3]);
    expect(await names()).toEqual([]);
  });

  it('waits for its owner when somebody else signs in', async () => {
    const p = await page();
    once(before, 'startWorkbook', lost());
    const id = await add(p);
    await until(p, id, 'offline');
    me = world.ben;
    p.retryArrival(id);
    await vi.waitFor(() => expect(p.arrivalState(id)).toBeUndefined());
    const next = await page();
    await next.resumeArrivals(world.ben.id);
    expect(next.arrivals()).toEqual([]);
    expect(await next.findArrival(id, world.ben.id)).toBeNull();
    expect(await next.store.listLocal()).toEqual([]);
    me = world.ana;
    await next.resumeArrivals(me.id);
    await until(next, id, 'done');
    expect((await stored(id)).value).toBe('first');
  });

  it('stays in this page and still goes up when the browser has no space', async () => {
    const p = await page();
    const put = vi.spyOn(IDBObjectStore.prototype, 'put').mockImplementation(() => {
      throw new DOMException('Full', 'QuotaExceededError');
    });
    once(before, 'startWorkbook', lost());
    const id = await add(p);
    await until(p, id, 'offline');
    expect(p.isOnlyInThisPage(id)).toBe(true);
    await p.updateArrival(id, { doc: await packed('second') });
    p.retryArrival(id);
    await until(p, id, 'done');
    put.mockRestore();
    expect((await stored(id)).value).toBe('second');
    expect(p.isOnlyInThisPage(id)).toBe(false);
  });

  it('takes its stamps along', async () => {
    const p = await page();
    const stamped = doc('first');
    const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };
    stamped.stamps = [
      { id: 'x', sheetId: 'sheet-1', range, approverId: null, approverName: 'Dee', requestedBy: 'Ana', requestedAt: 1000, stampedBy: null, stampedAt: null, fingerprint: null }
    ] as WorkbookDoc['stamps'];
    const id = await add(p, '', { doc: stamped });
    // The open sheet and the server call them the same.
    expect(stamped.stamps[0]!.id).toBe(`${id}-0`);
    await until(p, id, 'done');
    expect((await stored(id)).stamps).toMatchObject([{ id: `${id}-0`, approverName: 'Dee', range }]);
  });
});

describe('a workbook kept at sign-up', () => {
  it('goes up only when it’s asked for, whole', async () => {
    const p = await page();
    await p.store.saveLocal('a', 'Quote', doc('first'), new Uint8Array([1, 2, 3]));
    await p.store.saveLocal('b', 'Stock', doc('second'), null);
    const id = await p.arriveFromLocal('a', { userId: me.id, workspaceId: world.home });
    expect((await p.store.listLocal()).map((b) => b.id)).toEqual(['b']);
    await until(p, id, 'done');
    expect(await stored(id)).toMatchObject({ name: 'Quote', value: 'first', original: [1, 2, 3] });
    expect(await names()).toEqual(['Quote']);
  });

  it('is never without a place in the browser while the upload fails', async () => {
    const p = await page();
    await p.store.saveLocal('a', 'Quote', doc('first'), new Uint8Array([1, 2, 3]));
    before.send = () => {
      throw lost();
    };
    const id = await p.arriveFromLocal('a', { userId: me.id, workspaceId: world.home });
    await until(p, id, 'offline');
    const kept = await p.store.getArrival(id);
    expect(await valueIn(kept!.doc)).toBe('first');
    expect([...kept!.original!]).toEqual([1, 2, 3]);
  });

  it('keeps the file it came from when it’s saved here', async () => {
    const { store } = await page();
    await store.saveLocal('a', 'Quote', doc('first'), new Uint8Array([1, 2, 3]));
    await store.saveLocal('a', 'Quote 2', doc('changed'));
    const kept = await store.loadLocal('a');
    expect(kept).toMatchObject({ name: 'Quote 2' });
    expect([...kept!.original!]).toEqual([1, 2, 3]);
  });
});

describe('the server', () => {
  const NOTHING = 'This doesn’t exist, or you don’t have access to it.';
  const start = (who: Me, workspaceId: string, id: string) =>
    workbooks.startWorkbook(world.server.context, who, { id, workspaceId, size: 5, originalSize: null });

  it('gives the same answer for somebody else’s ID and for one that doesn’t exist', async () => {
    const { ben, other, id } = world;
    await expect(start(ben, other, id)).rejects.toThrow(NOTHING);
    await expect(start(ben, other, await newOwnId('user-nobody'))).rejects.toThrow(NOTHING);
    await expect(start(ben, other, 'made-up')).rejects.toThrow(NOTHING);
    expect(await start(ben, other, await newOwnId(ben.id))).toMatchObject({ made: null });
  });

  it('refuses stamps with IDs of another workbook', async () => {
    const { server, ben, other, id } = world;
    const own = await newOwnId(ben.id);
    const started = await start(ben, other, own);
    server.put(started.doc!, 'x');
    const stamp = { id: `${id}-0`, sheetId: 's', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, approverName: '', requestedBy: '', requestedAt: 1, stampedBy: null, stampedAt: null, fingerprint: null };
    await expect(
      workbooks.finishWorkbook(server.context, ben, { id: own, workspaceId: other, folderId: null, name: 'x', docUpload: started.doc!.id, originalUpload: null, stamps: [stamp] })
    ).rejects.toThrow(NOTHING);
  });

  it('puts a workbook under All workbooks when its folder is gone', async () => {
    const { server, ana, home } = world;
    const folder = await workspaces.createFolder(server.context, ana, { workspaceId: home, name: 'Quotes' });
    const p = await page();
    before.finishWorkbook = async () => {
      await workspaces.deleteFolder(server.context, ana, { workspaceId: home, folderId: folder.id });
    };
    const id = await add(p, 'first', { folderId: folder.id });
    await until(p, id, 'done');
    expect((await stored(id)).folderId).toBeNull();
  });

  it('leaves no files behind when a try stops halfway', async () => {
    const { server, ben, other } = world;
    const id = await newOwnId(ben.id);
    const files = server.files.size;
    const started = await workbooks.startWorkbook(server.context, ben, { id, workspaceId: other, size: 5, originalSize: 3 });
    server.put(started.doc!, 'x');
    const finish = { id, workspaceId: other, folderId: null, name: 'x', docUpload: started.doc!.id, originalUpload: started.original!.id, stamps: [] };
    // The original never came.
    await expect(workbooks.finishWorkbook(server.context, ben, finish)).rejects.toThrow();
    expect(server.files.size).toBe(files);
  });
});
