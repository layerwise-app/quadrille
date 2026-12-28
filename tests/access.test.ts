import { describe, expect, it } from 'vitest';
import { newOwnId } from '~/lib/ids';
import * as stamps from '~/server/stamps';
import * as workbooks from '~/server/workbooks';
import * as workspaces from '~/server/workspaces';
import { addWorkbook, contents, join, save, tokenIn, twoWorkspaces } from './helpers/steps';

const NOTHING = 'This doesn’t exist, or you don’t have access to it.';
const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };

describe('somebody outside a workspace', () => {
  it('learns nothing through any function, not even that a workbook exists', async () => {
    const { server, ana, ben, home, id } = await twoWorkspaces();
    const c = server.context;
    const own = await newOwnId(ben.id);
    const { versions } = await workbooks.listVersions(c, ana, { id });
    const folder = await workspaces.createFolder(c, ana, { workspaceId: home, name: 'Quotes' });
    const stamp = await stamps.requestStamp(c, ana, { id, sheetId: 's', range, rangeName: 'A1', approverId: null });
    const before = JSON.stringify(await workbooks.readWorkbook(c, ana, { id, penToken: null }));

    const attempts = (target: string, place: string) => [
      () => workbooks.readWorkbook(c, ben, { id: target, penToken: null }),
      () => workbooks.contentKey(c, ben.id, { id: target, part: 'doc', versionId: null }),
      () => workbooks.contentKey(c, ben.id, { id: target, part: 'original', versionId: null }),
      () => workbooks.contentKey(c, ben.id, { id: target, part: 'doc', versionId: versions[0]!.id }),
      () => workbooks.listVersions(c, ben, { id: target }),
      () => workbooks.nameVersion(c, ben, { id: target, name: 'Mine' }),
      () => workbooks.restoreVersion(c, ben, { id: target, versionId: versions[0]!.id }),
      () => workbooks.renameWorkbook(c, ben, { id: target, name: 'Mine' }),
      () => workbooks.moveWorkbook(c, ben, { id: target, folderId: null }),
      () => workbooks.copyWorkbook(c, ben, { id: target }),
      () => workbooks.starWorkbook(c, ben, { id: target, starred: true }),
      () => workbooks.trashWorkbook(c, ben, { id: target, trashed: true }),
      () => workbooks.deleteWorkbook(c, ben, { id: target }),
      () => workbooks.takePen(c, ben, { id: target, penToken: null }),
      () => workbooks.askForPen(c, ben, { id: target }),
      () => workbooks.answerAsk(c, ben, { id: target, penToken: 'x', give: true }),
      () => workbooks.startSave(c, ben, { id: target, size: 5 }),
      () => workbooks.readLink(c, ben, { id: target }),
      () => workbooks.makeLink(c, ben, { id: target, canDownload: true }),
      () => workbooks.setLinkDownload(c, ben, { id: target, canDownload: true }),
      () => workbooks.removeLink(c, ben, { id: target }),
      () => stamps.listApprovers(c, ben, { id: target }),
      () => stamps.requestStamp(c, ben, { id: target, sheetId: 's', range, rangeName: 'A1', approverId: null }),
      () => stamps.approveStamp(c, ben, { id: target, stampId: stamp.id, revision: 1, fingerprint: 'x' }),
      () => stamps.removeStamp(c, ben, { id: target, stampId: stamp.id }),
      () => workbooks.listWorkbooks(c, ben, { workspaceId: place, view: 'all', folderId: null, search: '', sort: 'name', direction: 'asc', page: 0 }),
      () => workbooks.startWorkbook(c, ben, { id: own, workspaceId: place, size: 5, originalSize: null }),
      () => workspaces.listMembers(c, ben, { workspaceId: place }),
      () => workspaces.renameWorkspace(c, ben, { workspaceId: place, name: 'Mine' }),
      () => workspaces.deleteWorkspace(c, ben, { workspaceId: place, name: 'Ana’s workspace' }),
      () => workspaces.changeMember(c, ben, { workspaceId: place, userId: ben.id, role: 'owner', canApprove: true }),
      () => workspaces.removeMember(c, ben, { workspaceId: place, userId: ana.id }),
      () => workspaces.createInvite(c, ben, { workspaceId: place, email: 'x@example.com', role: 'owner', canApprove: true }),
      () => workspaces.cancelInvite(c, ben, { workspaceId: place, inviteId: 'x' }),
      () => workspaces.listFolders(c, ben, { workspaceId: place }),
      () => workspaces.createFolder(c, ben, { workspaceId: place, name: 'Mine' }),
      () => workspaces.renameFolder(c, ben, { workspaceId: place, folderId: folder.id, name: 'Mine' }),
      () => workspaces.deleteFolder(c, ben, { workspaceId: place, folderId: folder.id })
    ];
    // The answer is the same for things that exist and things that don't.
    for (const attempt of attempts(id, home)) await expect(attempt()).rejects.toThrow(NOTHING);
    for (const attempt of attempts('no-such-id', 'no-such-place'))
      await expect(attempt()).rejects.toThrow(NOTHING);
    expect(JSON.stringify(await workbooks.readWorkbook(c, ana, { id, penToken: null }))).toBe(before);
  });

  it('can’t reach across with IDs from both workspaces', async () => {
    const { server, ana, ben, home, other, id } = await twoWorkspaces();
    const c = server.context;
    const theirs = await addWorkbook(server, ben, other, 'Mine');
    const { versions } = await workbooks.listVersions(c, ana, { id });
    const folder = await workspaces.createFolder(c, ana, { workspaceId: home, name: 'Quotes' });
    const stamp = await stamps.requestStamp(c, ana, { id, sheetId: 's', range, rangeName: 'A1', approverId: null });
    const invite = await workspaces.createInvite(c, ana, { workspaceId: home, email: 'cy@example.com', role: 'viewer', canApprove: false });
    const { invites } = await workspaces.listMembers(c, ana, { workspaceId: home });

    await expect(workbooks.contentKey(c, ben.id, { id: theirs, part: 'doc', versionId: versions[0]!.id })).rejects.toThrow(NOTHING);
    await expect(workbooks.restoreVersion(c, ben, { id: theirs, versionId: versions[0]!.id })).rejects.toThrow(NOTHING);
    await expect(workbooks.moveWorkbook(c, ben, { id: theirs, folderId: folder.id })).rejects.toThrow(NOTHING);
    await expect(workspaces.deleteFolder(c, ben, { workspaceId: other, folderId: folder.id })).rejects.toThrow(NOTHING);
    await expect(stamps.removeStamp(c, ben, { id: theirs, stampId: stamp.id })).rejects.toThrow(NOTHING);
    await workspaces.cancelInvite(c, ben, { workspaceId: other, inviteId: invites[0]!.id });
    expect(await workspaces.readInvite(c, tokenIn(invite.url))).not.toBeNull();

    // An upload that Ana started can't be finished by Ben, nor elsewhere.
    const upload = await workbooks.startSave(c, ana, { id, size: 4 });
    server.put(upload, 'Ana’s');
    await expect(
      workbooks.finishSave(c, ben, { id: theirs, upload: upload.id, penToken: null, revision: 1, places: [], removedStamps: [], versionName: null })
    ).rejects.toThrow(NOTHING);
    // Moving a stamp through a save only touches the workbook's own stamps.
    const { token } = await workbooks.takePen(c, ben, { id: theirs, penToken: null });
    await save(server, ben, theirs, 'x', 1, token, { removedStamps: [stamp.id], places: [{ id: stamp.id, sheetId: 'z', range }] });
    const { stamps: left } = await workbooks.readWorkbook(c, ana, { id, penToken: null });
    expect(left).toHaveLength(1);
    expect(left[0]!.sheetId).toBe('s');
  });
});

describe('a viewer', () => {
  it('reads and can’t change anything through any function', async () => {
    const { server, ana, ben, home, id } = await twoWorkspaces();
    const c = server.context;
    await join(server, ana, home, ben, 'viewer', true);
    expect(await contents(server, ben, id)).toBe('version 1');
    const own = await newOwnId(ben.id);
    const { versions } = await workbooks.listVersions(c, ben, { id });
    const stamp = await stamps.requestStamp(c, ana, { id, sheetId: 's', range, rangeName: 'A1', approverId: null });
    const upload = await workbooks.startSave(c, ana, { id, size: 4 });
    server.put(upload, 'fake');
    const saving = { id, penToken: null, revision: 1, places: [], removedStamps: [], versionName: null };
    const attempts = [
      () => workbooks.startSave(c, ben, { id, size: 5 }),
      () => workbooks.finishSave(c, ben, { ...saving, upload: upload.id }),
      () => workbooks.startWorkbook(c, ben, { id: own, workspaceId: home, size: 5, originalSize: null }),
      () => workbooks.finishWorkbook(c, ben, { id: own, workspaceId: home, folderId: null, name: 'x', docUpload: upload.id, originalUpload: null, stamps: [] }),
      () => workbooks.takePen(c, ben, { id, penToken: null }),
      () => workbooks.askForPen(c, ben, { id }),
      () => workbooks.nameVersion(c, ben, { id, name: 'x' }),
      () => workbooks.restoreVersion(c, ben, { id, versionId: versions[0]!.id }),
      () => workbooks.renameWorkbook(c, ben, { id, name: 'x' }),
      () => workbooks.copyWorkbook(c, ben, { id }),
      () => workbooks.trashWorkbook(c, ben, { id, trashed: true }),
      () => workbooks.makeLink(c, ben, { id, canDownload: false }),
      () => stamps.requestStamp(c, ben, { id, sheetId: 's', range, rangeName: 'A1', approverId: null }),
      // Asked to be an approver when invited, which a viewer never is.
      () => stamps.approveStamp(c, ben, { id, stampId: stamp.id, revision: 1, fingerprint: 'x' }),
      () => workspaces.createFolder(c, ben, { workspaceId: home, name: 'x' }),
      () => workspaces.createInvite(c, ben, { workspaceId: home, email: 'x@example.com', role: 'owner', canApprove: true }),
      () => workspaces.changeMember(c, ben, { workspaceId: home, userId: ben.id, role: 'owner', canApprove: true })
    ];
    for (const attempt of attempts) await expect(attempt()).rejects.toThrow();
    expect(await contents(server, ana, id)).toBe('version 1');
  });

  it('loses a pen it had as an editor', async () => {
    const { server, ana, ben, home, id } = await twoWorkspaces();
    await join(server, ana, home, ben, 'editor');
    const { token } = await workbooks.takePen(server.context, ben, { id, penToken: null });
    await workspaces.changeMember(server.context, ana, { workspaceId: home, userId: ben.id, role: 'viewer', canApprove: false });
    await expect(save(server, ben, id, 'late', 1, token)).rejects.toThrow('not change it');
  });
});

describe('invitations', () => {
  it('work once, for 1 address, and for 7 days', async () => {
    const { server, ana, ben, home } = await twoWorkspaces();
    const c = server.context;
    const cy = await server.person('Cy');
    const first = await workspaces.createInvite(c, ana, { workspaceId: home, email: ben.email, role: 'editor', canApprove: false });
    await expect(workspaces.acceptInvite(c, cy, tokenIn(first.url))).rejects.toThrow('ben@example.com');
    // Inviting the same person again replaces the link.
    const second = await workspaces.createInvite(c, ana, { workspaceId: home, email: ben.email, role: 'viewer', canApprove: false });
    await expect(workspaces.acceptInvite(c, ben, tokenIn(first.url))).rejects.toThrow(NOTHING);
    await workspaces.acceptInvite(c, ben, tokenIn(second.url));
    await workspaces.removeMember(c, ana, { workspaceId: home, userId: ben.id });
    await expect(workspaces.acceptInvite(c, ben, tokenIn(second.url))).rejects.toThrow(NOTHING);

    const late = await workspaces.createInvite(c, ana, { workspaceId: home, email: cy.email, role: 'editor', canApprove: false });
    server.wait(7 * 86_400_000 + 1);
    expect(await workspaces.readInvite(c, tokenIn(late.url))).toBeNull();
    await expect(workspaces.acceptInvite(c, cy, tokenIn(late.url))).rejects.toThrow(NOTHING);
  });

  it('go on when the day’s 60 emails are used up', async () => {
    const { server, ana, home } = await twoWorkspaces();
    const results = [];
    for (let i = 0; i < 62; i++)
      results.push(await workspaces.createInvite(server.context, ana, { workspaceId: home, email: `p${i}@example.com`, role: 'viewer', canApprove: false }));
    expect(server.sent).toHaveLength(60);
    expect(results.filter((r) => !r.sent)).toHaveLength(2);
    server.wait(86_400_000);
    const next = await workspaces.createInvite(server.context, ana, { workspaceId: home, email: 'p99@example.com', role: 'viewer', canApprove: false });
    expect(next.sent).toBe(true);
  });
});

describe('leaving', () => {
  it('needs another owner when other people stay', async () => {
    const { server, ana, ben, home } = await twoWorkspaces();
    const c = server.context;
    await join(server, ana, home, ben, 'editor');
    await expect(workspaces.removeMember(c, ana, { workspaceId: home, userId: ana.id })).rejects.toThrow('needs an owner');
    await expect(workspaces.changeMember(c, ana, { workspaceId: home, userId: ana.id, role: 'viewer', canApprove: false })).rejects.toThrow('needs an owner');
    await expect(workspaces.leaveEverything(c, ana.id)).rejects.toThrow('only owner');
    await workspaces.changeMember(c, ana, { workspaceId: home, userId: ben.id, role: 'owner', canApprove: true });
    await workspaces.removeMember(c, ana, { workspaceId: home, userId: ana.id });
  });

  it('takes the files of a deleted workspace or account with it, and no others', async () => {
    const { server, ana, ben, other, home } = await twoWorkspaces();
    const kept = await addWorkbook(server, ben, other, 'Mine', 'kept');
    expect(server.files.size).toBe(4);
    await workspaces.leaveEverything(server.context, ana.id);
    expect(server.files.size).toBe(2);
    expect(await contents(server, ben, kept)).toBe('kept');
    expect(server.database.prepare('select count(*) as n from workbook where workspace_id = ?').get(home)).toEqual({ n: 0 });
  });
});

describe('a link', () => {
  it('shows a workbook, and nothing once it’s off, replaced, or in Trash', async () => {
    const { server, ana, id } = await twoWorkspaces();
    const c = server.context;
    const first = await workbooks.makeLink(c, ana, { id, canDownload: false });
    // 128 bits in URL-safe base64
    expect(first.token).toMatch(/^[\w-]{22}$/);
    expect((await workbooks.readShared(c, first.token)).name).toBe('Season budget');
    await workbooks.sharedKey(c, first.token, 'doc');
    await expect(workbooks.sharedKey(c, first.token, 'original')).rejects.toThrow(NOTHING);
    await workbooks.setLinkDownload(c, ana, { id, canDownload: true });
    await workbooks.sharedKey(c, first.token, 'original');

    const second = await workbooks.makeLink(c, ana, { id, canDownload: true });
    await expect(workbooks.readShared(c, first.token)).rejects.toThrow(NOTHING);
    await workbooks.trashWorkbook(c, ana, { id, trashed: true });
    await expect(workbooks.readShared(c, second.token)).rejects.toThrow(NOTHING);
    await workbooks.trashWorkbook(c, ana, { id, trashed: false });
    await workbooks.readShared(c, second.token);
    await workbooks.removeLink(c, ana, { id });
    for (const part of ['doc', 'original'] as const)
      await expect(workbooks.sharedKey(c, second.token, part)).rejects.toThrow(NOTHING);
    await expect(workbooks.readShared(c, second.token)).rejects.toThrow(NOTHING);
  });
});
