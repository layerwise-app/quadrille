import { newOwnId } from '~/lib/ids';
import type { Me } from '~/server/context';
import * as workbooks from '~/server/workbooks';
import * as workspaces from '~/server/workspaces';
import { testServer } from './server';

type Server = ReturnType<typeof testServer>;

export const tokenIn = (url: string) => url.split('/').at(-1)!;

export async function join(
  server: Server,
  owner: Me,
  workspaceId: string,
  person: Me,
  role: 'owner' | 'editor' | 'viewer',
  canApprove = false
) {
  const { url } = await workspaces.createInvite(server.context, owner, {
    workspaceId,
    email: person.email,
    role,
    canApprove
  });
  await workspaces.acceptInvite(server.context, person, tokenIn(url));
}

export async function addWorkbook(
  server: Server,
  me: Me,
  workspaceId: string,
  name: string,
  contents = 'version 1',
  original: string | null = 'the .xlsx file'
) {
  const id = await newOwnId(me.id);
  const started = await workbooks.startWorkbook(server.context, me, {
    id,
    workspaceId,
    size: contents.length,
    originalSize: original?.length ?? null
  });
  if (started.made) throw new Error('A new ID can’t be in use.');
  server.put(started.doc, contents);
  if (started.original) server.put(started.original, original!);
  await workbooks.finishWorkbook(server.context, me, {
    id,
    workspaceId,
    folderId: null,
    name,
    docUpload: started.doc.id,
    originalUpload: started.original?.id ?? null,
    stamps: []
  });
  return id;
}

export async function save(
  server: Server,
  me: Me,
  id: string,
  contents: string,
  revision: number,
  penToken: string | null,
  more: Partial<workbooks.SaveInput> = {}
) {
  const upload = await workbooks.startSave(server.context, me, {
    id,
    size: contents.length
  });
  server.put(upload, contents);
  return workbooks.finishSave(server.context, me, {
    id,
    upload: upload.id,
    penToken,
    revision,
    places: [],
    removedStamps: [],
    versionName: null,
    ...more
  });
}

/** What a member reads when they open the workbook. */
export async function contents(server: Server, me: Me, id: string) {
  const { key } = await workbooks.contentKey(server.context, me.id, {
    id,
    part: 'doc',
    versionId: null
  });
  return server.files.get(key);
}

/** 2 people with their own workspaces, and a workbook in the first one. */
export async function twoWorkspaces() {
  const server = testServer();
  const ana = await server.person('Ana');
  const ben = await server.person('Ben');
  const [home] = await workspaces.listWorkspaces(server.context, ana);
  const [other] = await workspaces.listWorkspaces(server.context, ben);
  const id = await addWorkbook(server, ana, home!.id, 'Season budget');
  return { server, ana, ben, home: home!.id, other: other!.id, id };
}
