import { describe, expect, it } from 'vitest';
import * as stamps from '~/server/stamps';
import * as workbooks from '~/server/workbooks';
import * as workspaces from '~/server/workspaces';
import { contents, join, save, twoWorkspaces } from './helpers/steps';

async function together() {
  const all = await twoWorkspaces();
  await join(all.server, all.ana, all.home, all.ben, 'editor', true);
  return all;
}
const all = { view: 'all', folderId: null, search: '', sort: 'updated', direction: 'desc', page: 0 } as const;

describe('the pen', () => {
  it('goes to the first to edit and is free 60 seconds after the last save', async () => {
    const { server, ana, ben, id } = await together();
    const c = server.context;
    const [a, b] = await Promise.all([
      workbooks.takePen(c, ana, { id, penToken: null }),
      workbooks.takePen(c, ben, { id, penToken: null })
    ]);
    expect([a.token, b.token].filter(Boolean)).toHaveLength(1);
    server.wait(50_000);
    expect(await save(server, ana, id, 'version 2', 1, a.token)).toEqual({ saved: true, revision: 2 });
    server.wait(59_000);
    expect((await workbooks.takePen(c, ben, { id, penToken: null })).token).toBeNull();
    const seen = await workbooks.readWorkbook(c, ben, { id, penToken: null });
    expect(seen.pen).toMatchObject({ holder: 'other', name: 'Ana' });
    server.wait(2_000);
    expect((await workbooks.takePen(c, ben, { id, penToken: null })).token).toBeTruthy();
  });

  it('can be asked for, kept, and given', async () => {
    const { server, ana, ben, id } = await together();
    const c = server.context;
    const cy = await server.person('Cy');
    const { token } = await workbooks.takePen(c, ana, { id, penToken: null });
    await workbooks.askForPen(c, ben, { id });
    expect((await workbooks.readWorkbook(c, ana, { id, penToken: token })).pen.ask).toEqual({ name: 'Ben', mine: false, kept: false });
    await workbooks.answerAsk(c, ana, { id, penToken: token!, give: false });
    expect((await workbooks.readWorkbook(c, ben, { id, penToken: null })).pen.ask).toMatchObject({ mine: true, kept: true });
    // Only the holder can give it.
    await workbooks.answerAsk(c, ben, { id, penToken: 'made-up', give: true });
    expect((await workbooks.takePen(c, ben, { id, penToken: null })).token).toBeNull();
    await workbooks.answerAsk(c, ana, { id, penToken: token!, give: true });
    await expect(workbooks.takePen(c, cy, { id, penToken: null })).rejects.toThrow();
    expect((await workbooks.takePen(c, ana, { id, penToken: token })).token).toBeNull();
    expect((await workbooks.takePen(c, ben, { id, penToken: null })).token).toBeTruthy();
  });

  it('never loses the work of somebody who was offline', async () => {
    const { server, ana, ben, home, id } = await together();
    const c = server.context;
    const a = await workbooks.takePen(c, ana, { id, penToken: null });
    await save(server, ana, id, 'Ana 2', 1, a.token);
    // Ana goes offline and keeps typing; Ben takes over and saves.
    server.wait(61_000);
    const b = await workbooks.takePen(c, ben, { id, penToken: null });
    expect(await save(server, ben, id, 'Ben 3', 2, b.token)).toEqual({ saved: true, revision: 3 });
    const late = await save(server, ana, id, 'Ana offline', 2, a.token);
    expect(late).toMatchObject({ saved: false, copyName: 'Season budget (Ana’s copy, Dec 28)' });
    expect(await contents(server, ben, id)).toBe('Ben 3');
    if (late.saved) throw new Error('unreachable');
    expect(await contents(server, ben, late.copyId)).toBe('Ana offline');
    const { rows } = await workbooks.listWorkbooks(c, ben, { workspaceId: home, ...all });
    expect(rows).toHaveLength(2);
  });

  it('comes back when nobody else edited in the meantime', async () => {
    const { server, ana, id } = await together();
    const { token } = await workbooks.takePen(server.context, ana, { id, penToken: null });
    server.wait(3_600_000);
    expect(await save(server, ana, id, 'after lunch', 1, token)).toEqual({ saved: true, revision: 2 });
  });
});

describe('saving', () => {
  it('never replaces a newer version with an older one, even with the pen', async () => {
    const { server, ana, id } = await together();
    const { token } = await workbooks.takePen(server.context, ana, { id, penToken: null });
    await save(server, ana, id, 'two', 1, token);
    expect((await save(server, ana, id, 'stale', 1, token)).saved).toBe(false);
    expect(await contents(server, ana, id)).toBe('two');
    // 2 saves at the same moment: 1 wins and the other is kept.
    const both = await Promise.all([save(server, ana, id, 'x', 2, token), save(server, ana, id, 'y', 2, token)]);
    expect(both.filter((s) => s.saved)).toHaveLength(1);
  });

  it('refuses a save without the pen and keeps it as a copy', async () => {
    const { server, ana, ben, id } = await together();
    await workbooks.takePen(server.context, ana, { id, penToken: null });
    const kept = await save(server, ben, id, 'no pen', 1, null);
    expect(kept.saved).toBe(false);
    expect(await contents(server, ana, id)).toBe('version 1');
  });

  it('keeps 1 version an hour, named versions, and 50 in all', async () => {
    const { server, ana, id } = await together();
    const c = server.context;
    const { token } = await workbooks.takePen(c, ana, { id, penToken: null });
    let revision = 1;
    const next = async (text: string, versionName: string | null = null) => {
      const done = await save(server, ana, id, text, revision, token, { versionName });
      if (!done.saved) throw new Error('not saved');
      revision = done.revision;
    };
    for (let i = 0; i < 4; i++) await next(`same hour ${i}`);
    expect((await workbooks.listVersions(c, ana, { id })).versions).toHaveLength(1);
    // Contents of replaced saves don't pile up: 1 version and the .xlsx file.
    expect(server.files.size).toBe(2);
    await next('signed', 'Signed quote');
    for (let hour = 0; hour < 60; hour++) {
      server.wait(3_600_000);
      await next(`hour ${hour}`);
    }
    const { versions } = await workbooks.listVersions(c, ana, { id });
    expect(versions).toHaveLength(50);
    expect(versions.some((v) => v.name === 'Signed quote')).toBe(true);
    expect(server.files.size).toBe(51);
  });

  it('restores a version as a new one', async () => {
    const { server, ana, ben, id } = await together();
    const c = server.context;
    const { token } = await workbooks.takePen(c, ana, { id, penToken: null });
    server.wait(3_600_000);
    await save(server, ana, id, 'second', 1, token);
    const first = (await workbooks.listVersions(c, ana, { id })).versions.at(-1)!;
    await expect(workbooks.restoreVersion(c, ben, { id, versionId: first.id })).rejects.toThrow('Ana is editing');
    const { revision } = await workbooks.restoreVersion(c, ana, { id, versionId: first.id });
    expect(revision).toBe(3);
    expect(await contents(server, ana, id)).toBe('version 1');
    const { versions } = await workbooks.listVersions(c, ana, { id });
    const before = versions.find((v) => v.name === 'Before restoring')!;
    const { key } = await workbooks.contentKey(c, ana.id, { id, part: 'doc', versionId: before.id });
    expect(server.files.get(key)).toBe('second');
  });
});

describe('Trash', () => {
  it('empties itself after 30 days when a list is opened', async () => {
    const { server, ana, home, id } = await together();
    const c = server.context;
    const copy = await workbooks.copyWorkbook(c, ana, { id });
    await expect(workbooks.deleteWorkbook(c, ana, { id })).rejects.toThrow('Trash first');
    await workbooks.trashWorkbook(c, ana, { id, trashed: true });
    const trash = () => workbooks.listWorkbooks(c, ana, { workspaceId: home, ...all, view: 'trash' });
    server.wait(29 * 86_400_000);
    expect((await trash()).total).toBe(1);
    server.wait(2 * 86_400_000);
    expect((await trash()).total).toBe(0);
    // The copy still uses the same files.
    expect(await contents(server, ana, copy.id)).toBe('version 1');
    expect(server.files.size).toBe(2);
  });
});

describe('the list', () => {
  it('searches, sorts, and pages on the server', async () => {
    const { server, ana, home, id } = await together();
    const c = server.context;
    for (let i = 0; i < 60; i++) {
      server.wait(1000);
      const copy = await workbooks.copyWorkbook(c, ana, { id });
      await workbooks.renameWorkbook(c, ana, { id: copy.id, name: `Quote ${String(i).padStart(2, '0')}${i === 7 ? ' 50%_off' : ''}` });
    }
    const list = (more: Partial<workbooks.ListInput>) => workbooks.listWorkbooks(c, ana, { workspaceId: home, ...all, ...more });
    const first = await list({ sort: 'name', direction: 'asc' });
    expect([first.total, first.rows.length, first.rows[0]!.name]).toEqual([61, 50, 'Quote 00']);
    const second = await list({ sort: 'name', direction: 'asc', page: 1 });
    expect(second.rows.map((r) => r.name).at(-1)).toBe('Season budget');
    expect((await list({ search: '%_' })).total).toBe(1);
    expect((await list({ search: 'quote' })).total).toBe(60);
    await workbooks.starWorkbook(c, ana, { id, starred: true });
    expect((await list({ view: 'starred' })).rows.map((r) => r.id)).toEqual([id]);
  });
});

describe('stamps on the server', () => {
  const range = { startRow: 3, endRow: 9, startColumn: 1, endColumn: 2 };
  it('come from the person who was asked, on the newest revision', async () => {
    const { server, ana, ben, home, id } = await together();
    const c = server.context;
    const cy = await server.person('Cy');
    await join(server, ana, home, cy, 'editor', false);
    const asked = await stamps.requestStamp(c, cy, { id, sheetId: 's', range, rangeName: 'Budget!B4:C10', approverId: ben.id });
    expect(asked.sent).toBe(1);
    await expect(
      stamps.requestStamp(c, cy, { id, sheetId: 's', range, rangeName: 'Budget!B4:C10', approverId: null })
    ).rejects.toThrow('waiting for a stamp already');
    expect(server.sent.at(-1)).toMatchObject({ to: ben.email, subject: 'Cy asks for your stamp on Season budget' });
    const give = (me: typeof ana, revision: number) =>
      stamps.approveStamp(c, me, { id, stampId: asked.id, revision, fingerprint: 'f1' });
    await expect(give(cy, 1)).rejects.toThrow('Somebody else');
    await expect(give(ana, 1)).rejects.toThrow('Somebody else');
    const { token } = await workbooks.takePen(c, cy, { id, penToken: null });
    await save(server, cy, id, 'changed', 1, token, { places: [{ id: asked.id, sheetId: 's', range: { ...range, startRow: 4, endRow: 10 } }] });
    await expect(give(ben, 1)).rejects.toThrow('changed while you were looking');
    await give(ben, 2);
    const [stamp] = (await workbooks.readWorkbook(c, ana, { id, penToken: null })).stamps;
    expect(stamp).toMatchObject({ stampedBy: 'Ben', fingerprint: 'f1', range: { startRow: 4, endRow: 10 } });
    await expect(stamps.removeStamp(c, cy, { id, stampId: asked.id })).rejects.toThrow('Only an approver');
    await stamps.removeStamp(c, ben, { id, stampId: asked.id });
  });

  it('only go to people who may approve', async () => {
    const { server, ana, ben, home, id } = await together();
    await workspaces.changeMember(server.context, ana, { workspaceId: home, userId: ben.id, role: 'viewer', canApprove: true });
    await expect(
      stamps.requestStamp(server.context, ana, { id, sheetId: 's', range, rangeName: 'A1', approverId: ben.id })
    ).rejects.toThrow('can’t approve');
  });
});
