import { createMiddleware, createServerFn } from '@tanstack/react-start';
import { getRequestHeaders, getRequestUrl } from '@tanstack/react-start/server';
import { env } from 'cloudflare:workers';
import { db } from '~/db';
import { auth } from '~/lib/auth';
import { config } from '~/quadrille.config';
import { Refusal, type Context, type Me } from './context';
import * as is from './input';
import * as stamps from './stamps';
import * as workbooks from './workbooks';
import * as workspaces from './workspaces';

/**
 * Every function a browser can call. Each one checks the session here and
 * the membership, role, or link inside the rule it calls.
 */
export const serverContext = (): Context => ({
  db,
  storage: env.STORAGE,
  email: env.EMAIL,
  now: Date.now,
  origin: getRequestUrl().origin
});

export async function currentUser(): Promise<Me | null> {
  const session = await auth.api.getSession({ headers: getRequestHeaders() });
  if (!session || session.user.banned) return null;
  const { id, name, email, emailVerified } = session.user;
  return { id, name, email, emailVerified };
}

/** Shows what a rule said and nothing about other failures. */
const plainErrors = createMiddleware({ type: 'function' }).server(
  async ({ next }) => {
    try {
      return await next();
    } catch (error) {
      if (error instanceof Refusal) throw new Error(error.message);
      if (error instanceof Error) {
        console.error(error);
        throw new Error('Something went wrong. Try again in a moment.');
      }
      throw error;
    }
  }
);

const signedIn = createMiddleware({ type: 'function' })
  .middleware([plainErrors])
  .server(async ({ next }) => {
    const me = config.features.accounts ? await currentUser() : null;
    if (!me) throw new Refusal('Sign in to do this.');
    return next({ context: { me, context: serverContext() } });
  });

const get = createServerFn({ method: 'GET' }).middleware([signedIn]);
const post = createServerFn({ method: 'POST' }).middleware([signedIn]);

const role = is.oneOf('owner', 'editor', 'viewer');
const inWorkspace = is.shape({ workspaceId: is.id });
const inWorkbook = is.shape({ id: is.id });

// Workspaces

export const listWorkspaces = get.handler(({ context: c }) =>
  workspaces.listWorkspaces(c.context, c.me)
);

export const renameWorkspace = post
  .validator(is.shape({ workspaceId: is.id, name: is.name }))
  .handler(({ data, context: c }) =>
    workspaces.renameWorkspace(c.context, c.me, data)
  );

export const deleteWorkspace = post
  .validator(is.shape({ workspaceId: is.id, name: is.text(200) }))
  .handler(({ data, context: c }) =>
    workspaces.deleteWorkspace(c.context, c.me, data)
  );

export const listMembers = get
  .validator(inWorkspace)
  .handler(({ data, context: c }) =>
    workspaces.listMembers(c.context, c.me, data)
  );

export const changeMember = post
  .validator(
    is.shape({ workspaceId: is.id, userId: is.id, role, canApprove: is.bool })
  )
  .handler(({ data, context: c }) =>
    workspaces.changeMember(c.context, c.me, data)
  );

export const removeMember = post
  .validator(is.shape({ workspaceId: is.id, userId: is.id }))
  .handler(({ data, context: c }) =>
    workspaces.removeMember(c.context, c.me, data)
  );

export const createInvite = post
  .validator(
    is.shape({ workspaceId: is.id, email: is.email, role, canApprove: is.bool })
  )
  .handler(({ data, context: c }) =>
    workspaces.createInvite(c.context, c.me, data)
  );

export const cancelInvite = post
  .validator(is.shape({ workspaceId: is.id, inviteId: is.id }))
  .handler(({ data, context: c }) =>
    workspaces.cancelInvite(c.context, c.me, data)
  );

export const readInvite = createServerFn({ method: 'GET' })
  .middleware([plainErrors])
  .validator(is.shape({ token: is.id }))
  .handler(async ({ data }) => {
    if (!config.features.accounts) return null;
    const [invite, me] = await Promise.all([
      workspaces.readInvite(serverContext(), data.token),
      currentUser()
    ]);
    return { invite, me: me && { email: me.email } };
  });

export const acceptInvite = post
  .validator(is.shape({ token: is.id }))
  .handler(({ data, context: c }) =>
    workspaces.acceptInvite(c.context, c.me, data.token)
  );

export const listFolders = get
  .validator(inWorkspace)
  .handler(({ data, context: c }) =>
    workspaces.listFolders(c.context, c.me, data)
  );

export const createFolder = post
  .validator(is.shape({ workspaceId: is.id, name: is.name }))
  .handler(({ data, context: c }) =>
    workspaces.createFolder(c.context, c.me, data)
  );

export const renameFolder = post
  .validator(is.shape({ workspaceId: is.id, folderId: is.id, name: is.name }))
  .handler(({ data, context: c }) =>
    workspaces.renameFolder(c.context, c.me, data)
  );

export const deleteFolder = post
  .validator(is.shape({ workspaceId: is.id, folderId: is.id }))
  .handler(({ data, context: c }) =>
    workspaces.deleteFolder(c.context, c.me, data)
  );

// Workbooks

export const listWorkbooks = get
  .validator(
    is.shape({
      workspaceId: is.id,
      view: is.oneOf('all', 'starred', 'trash'),
      folderId: is.maybe(is.id),
      search: is.text(120),
      sort: is.oneOf('name', 'owner', 'updated'),
      direction: is.oneOf('asc', 'desc'),
      page: is.whole(100_000)
    })
  )
  .handler(({ data, context: c }) =>
    workbooks.listWorkbooks(c.context, c.me, data)
  );

export const readWorkbook = get
  .validator(is.shape({ id: is.id, penToken: is.maybe(is.id) }))
  .handler(({ data, context: c }) =>
    workbooks.readWorkbook(c.context, c.me, data)
  );

const size = is.whole(1_000_000_000);

export const startWorkbook = post
  .validator(
    is.shape({ workspaceId: is.id, size, originalSize: is.maybe(size) })
  )
  .handler(({ data, context: c }) =>
    workbooks.startWorkbook(c.context, c.me, data)
  );

const when = is.whole(8_640_000_000_000_000);

export const finishWorkbook = post
  .validator(
    is.shape({
      workspaceId: is.id,
      folderId: is.maybe(is.id),
      name: is.name,
      docUpload: is.id,
      originalUpload: is.maybe(is.id),
      stamps: is.list(
        is.shape({
          id: is.id,
          sheetId: is.id,
          range: is.range,
          approverName: is.text(200),
          requestedBy: is.text(200),
          requestedAt: when,
          stampedBy: is.maybe(is.text(200)),
          stampedAt: is.maybe(when),
          fingerprint: is.maybe(is.text(100))
        }),
        200
      )
    })
  )
  .handler(({ data, context: c }) =>
    workbooks.finishWorkbook(c.context, c.me, data)
  );

export const renameWorkbook = post
  .validator(is.shape({ id: is.id, name: is.name }))
  .handler(({ data, context: c }) =>
    workbooks.renameWorkbook(c.context, c.me, data)
  );

export const moveWorkbook = post
  .validator(is.shape({ id: is.id, folderId: is.maybe(is.id) }))
  .handler(({ data, context: c }) =>
    workbooks.moveWorkbook(c.context, c.me, data)
  );

export const copyWorkbook = post
  .validator(inWorkbook)
  .handler(({ data, context: c }) =>
    workbooks.copyWorkbook(c.context, c.me, data)
  );

export const starWorkbook = post
  .validator(is.shape({ id: is.id, starred: is.bool }))
  .handler(({ data, context: c }) =>
    workbooks.starWorkbook(c.context, c.me, data)
  );

export const trashWorkbook = post
  .validator(is.shape({ id: is.id, trashed: is.bool }))
  .handler(({ data, context: c }) =>
    workbooks.trashWorkbook(c.context, c.me, data)
  );

export const deleteWorkbook = post
  .validator(inWorkbook)
  .handler(({ data, context: c }) =>
    workbooks.deleteWorkbook(c.context, c.me, data)
  );

// Saving and the pen

export const takePen = post
  .validator(is.shape({ id: is.id, penToken: is.maybe(is.id) }))
  .handler(({ data, context: c }) => workbooks.takePen(c.context, c.me, data));

export const askForPen = post
  .validator(inWorkbook)
  .handler(({ data, context: c }) =>
    workbooks.askForPen(c.context, c.me, data)
  );

export const answerAsk = post
  .validator(is.shape({ id: is.id, penToken: is.id, give: is.bool }))
  .handler(({ data, context: c }) =>
    workbooks.answerAsk(c.context, c.me, data)
  );

export const startSave = post
  .validator(is.shape({ id: is.id, size }))
  .handler(({ data, context: c }) =>
    workbooks.startSave(c.context, c.me, data)
  );

export const finishSave = post
  .validator(
    is.shape({
      id: is.id,
      upload: is.id,
      penToken: is.maybe(is.id),
      revision: is.whole(1_000_000_000),
      places: is.list(
        is.shape({ id: is.id, sheetId: is.id, range: is.range }),
        200
      ),
      removedStamps: is.list(is.id, 200),
      versionName: is.maybe(is.name)
    })
  )
  .handler(({ data, context: c }) =>
    workbooks.finishSave(c.context, c.me, data)
  );

// Versions

export const listVersions = get
  .validator(inWorkbook)
  .handler(({ data, context: c }) =>
    workbooks.listVersions(c.context, c.me, data)
  );

export const nameVersion = post
  .validator(is.shape({ id: is.id, name: is.name }))
  .handler(({ data, context: c }) =>
    workbooks.nameVersion(c.context, c.me, data)
  );

export const restoreVersion = post
  .validator(is.shape({ id: is.id, versionId: is.id }))
  .handler(({ data, context: c }) =>
    workbooks.restoreVersion(c.context, c.me, data)
  );

// Links

export const readLink = get
  .validator(inWorkbook)
  .handler(({ data, context: c }) => workbooks.readLink(c.context, c.me, data));

export const makeLink = post
  .validator(is.shape({ id: is.id, canDownload: is.bool }))
  .handler(({ data, context: c }) => workbooks.makeLink(c.context, c.me, data));

export const setLinkDownload = post
  .validator(is.shape({ id: is.id, canDownload: is.bool }))
  .handler(({ data, context: c }) =>
    workbooks.setLinkDownload(c.context, c.me, data)
  );

export const removeLink = post
  .validator(inWorkbook)
  .handler(({ data, context: c }) =>
    workbooks.removeLink(c.context, c.me, data)
  );

export const readShared = createServerFn({ method: 'GET' })
  .middleware([plainErrors])
  .validator(is.shape({ token: is.id }))
  .handler(async ({ data }) => {
    try {
      return await workbooks.readShared(serverContext(), data.token);
    } catch (error) {
      // A link that was turned off looks like one that never was.
      if (error instanceof Refusal) return null;
      throw error;
    }
  });

// Stamps

export const listApprovers = get
  .validator(inWorkbook)
  .handler(({ data, context: c }) =>
    stamps.listApprovers(c.context, c.me, data)
  );

export const requestStamp = post
  .validator(
    is.shape({
      id: is.id,
      sheetId: is.id,
      range: is.range,
      rangeName: is.text(200),
      approverId: is.maybe(is.id)
    })
  )
  .handler(({ data, context: c }) =>
    stamps.requestStamp(c.context, c.me, data)
  );

export const approveStamp = post
  .validator(
    is.shape({
      id: is.id,
      stampId: is.id,
      revision: is.whole(1_000_000_000),
      fingerprint: is.text(100)
    })
  )
  .handler(({ data, context: c }) =>
    stamps.approveStamp(c.context, c.me, data)
  );

export const removeStamp = post
  .validator(is.shape({ id: is.id, stampId: is.id }))
  .handler(({ data, context: c }) =>
    stamps.removeStamp(c.context, c.me, data)
  );
