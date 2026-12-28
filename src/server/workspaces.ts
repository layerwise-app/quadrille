import { and, asc, count, eq, gt, isNull, ne, sql } from 'drizzle-orm';
import {

  folder,
  invite,
  member,
  user,
  workbook,
  workspace,
  type Role
} from '~/db/schema';
import { newId, newToken } from '~/lib/ids';
import { config } from '~/quadrille.config';
import { requireMember } from './access';
import { hashToken, notFound, Refusal, type Context, type Me } from './context';
import { deleteWorkspaceFiles } from './files';
import { inviteEmail, sendEmail } from './mail';

const DAY = 86_400_000;

/** The person's workspaces; a new account gets its first one here. */
export async function listWorkspaces(context: Context, me: Me) {
  const read = () =>
    context.db
      .select({
        id: workspace.id,
        name: workspace.name,
        role: member.role,
        canApprove: member.canApprove
      })
      .from(member)
      .innerJoin(workspace, eq(workspace.id, member.workspaceId))
      .where(eq(member.userId, me.id))
      .orderBy(asc(member.createdAt), asc(workspace.id));
  const found = await read();
  if (found.length) return found;
  // The ID comes from the account, so 2 requests at once can't make 2.
  const id = `ws-${(await hashToken(me.id)).slice(0, 20)}`;
  const createdAt = new Date(context.now());
  const first = me.name.trim().split(/\s+/)[0] || 'My';
  await context.db.batch([
    context.db
      .insert(workspace)
      .values({ id, name: `${first}’s workspace`, createdAt })
      .onConflictDoNothing(),
    context.db
      .insert(member)
      .values({
        workspaceId: id,
        userId: me.id,
        role: 'owner',
        canApprove: true,
        createdAt
      })
      .onConflictDoNothing()
  ]);
  return read();
}

export async function renameWorkspace(
  context: Context,
  me: Me,
  input: { workspaceId: string; name: string }
) {
  await requireMember(context, me.id, input.workspaceId, 'owner');
  await context.db
    .update(workspace)
    .set({ name: input.name })
    .where(eq(workspace.id, input.workspaceId));
}

export async function removeWorkspace(
  context: Context,
  workspaceId: string
): Promise<void> {
  // The rows go first: from then on nobody can reach the files.
  await context.db.delete(workspace).where(eq(workspace.id, workspaceId));
  await deleteWorkspaceFiles(context, workspaceId);
}

export async function deleteWorkspace(
  context: Context,
  me: Me,
  input: { workspaceId: string; name: string }
) {
  await requireMember(context, me.id, input.workspaceId, 'owner');
  const [found] = await context.db
    .select({ name: workspace.name })
    .from(workspace)
    .where(eq(workspace.id, input.workspaceId));
  if (found?.name !== input.name)
    throw new Refusal('Type the workspace’s name exactly to delete it.');
  await removeWorkspace(context, input.workspaceId);
}

/**
 * Before an account goes: workspaces nobody else uses go with it, and a
 * workspace with other people needs another owner first.
 */
export async function leaveEverything(
  context: Context,
  userId: string
): Promise<void> {
  const mine = await context.db
    .select({ id: workspace.id, name: workspace.name, role: member.role })
    .from(member)
    .innerJoin(workspace, eq(workspace.id, member.workspaceId))
    .where(eq(member.userId, userId));
  const alone: string[] = [];
  for (const place of mine) {
    const others = await context.db
      .select({ role: member.role })
      .from(member)
      .where(and(eq(member.workspaceId, place.id), ne(member.userId, userId)));
    if (!others.length) alone.push(place.id);
    else if (place.role === 'owner' && !others.some((o) => o.role === 'owner'))
      throw new Refusal(
        `Other people use “${place.name}”, and you’re its only owner. Make somebody else an owner, or delete the workspace first.`
      );
  }
  for (const id of alone) await removeWorkspace(context, id);
}

// Members ----------------------------------------------------------------

export async function listMembers(
  context: Context,
  me: Me,
  input: { workspaceId: string }
) {
  const { role } = await requireMember(context, me.id, input.workspaceId);
  const [members, invites] = await Promise.all([
    context.db
      .select({
        id: user.id,
        name: user.name,
        email: user.email,
        role: member.role,
        canApprove: member.canApprove,
        joinedAt: member.createdAt
      })
      .from(member)
      .innerJoin(user, eq(user.id, member.userId))
      .where(eq(member.workspaceId, input.workspaceId))
      .orderBy(asc(member.createdAt)),
    role === 'owner'
      ? context.db
          .select({
            id: invite.id,
            email: invite.email,
            role: invite.role,
            canApprove: invite.canApprove,
            invitedBy: invite.invitedBy,
            expiresAt: invite.expiresAt
          })
          .from(invite)
          .where(
            and(
              eq(invite.workspaceId, input.workspaceId),
              isNull(invite.acceptedAt)
            )
          )
          .orderBy(asc(invite.createdAt))
      : Promise.resolve([])
  ]);
  return { members, invites };
}

/** True while another owner exists, checked in the same statement. */
const anotherOwner = (workspaceId: string, userId: string) =>
  sql`exists (select 1 from ${member} as other where other.workspace_id = ${workspaceId} and other.role = 'owner' and other.user_id <> ${userId})`;

const LAST_OWNER =
  'A workspace needs an owner. Make somebody else an owner first.';

export async function changeMember(
  context: Context,
  me: Me,
  input: {
    workspaceId: string;
    userId: string;
    role: Role;
    canApprove: boolean;
  }
) {
  await requireMember(context, me.id, input.workspaceId, 'owner');
  const { role } = await requireMember(context, input.userId, input.workspaceId);
  const changed = await context.db
    .update(member)
    .set({
      role: input.role,
      canApprove: input.role !== 'viewer' && input.canApprove
    })
    .where(
      and(
        eq(member.workspaceId, input.workspaceId),
        eq(member.userId, input.userId),
        role === 'owner' && input.role !== 'owner'
          ? anotherOwner(input.workspaceId, input.userId)
          : undefined
      )
    )
    .returning({ role: member.role });
  if (!changed.length) throw new Refusal(LAST_OWNER);
}

/** An owner removes somebody, or anybody leaves. */
export async function removeMember(
  context: Context,
  me: Me,
  input: { workspaceId: string; userId: string }
) {
  await requireMember(
    context,
    me.id,
    input.workspaceId,
    me.id === input.userId ? 'viewer' : 'owner'
  );
  const { role } = await requireMember(context, input.userId, input.workspaceId);
  const gone = await context.db
    .delete(member)
    .where(
      and(
        eq(member.workspaceId, input.workspaceId),
        eq(member.userId, input.userId),
        role === 'owner'
          ? anotherOwner(input.workspaceId, input.userId)
          : undefined
      )
    )
    .returning({ role: member.role });
  if (!gone.length) throw new Refusal(LAST_OWNER);
  // They don't keep the pen of a workbook they can't see.
  await context.db
    .update(workbook)
    .set({ penUserId: null, penName: null, penToken: null, penUntil: null })
    .where(
      and(
        eq(workbook.workspaceId, input.workspaceId),
        eq(workbook.penUserId, input.userId)
      )
    );
}

// Invitations ------------------------------------------------------------

export async function createInvite(
  context: Context,
  me: Me,
  input: { workspaceId: string; email: string; role: Role; canApprove: boolean }
) {
  await requireMember(context, me.id, input.workspaceId, 'owner');
  if (!me.emailVerified)
    throw new Refusal('Confirm your email address before you invite people.');
  const [place] = await context.db
    .select({ name: workspace.name })
    .from(workspace)
    .where(eq(workspace.id, input.workspaceId));
  const [already] = await context.db
    .select({ id: user.id })
    .from(member)
    .innerJoin(user, eq(user.id, member.userId))
    .where(
      and(
        eq(member.workspaceId, input.workspaceId),
        eq(sql`lower(${user.email})`, input.email)
      )
    );
  if (already) throw new Refusal('This person is already in the workspace.');
  const [open] = await context.db
    .select({ total: count() })
    .from(invite)
    .where(
      and(eq(invite.workspaceId, input.workspaceId), isNull(invite.acceptedAt))
    );
  if ((open?.total ?? 0) >= 100)
    throw new Refusal('100 invitations are open. Cancel some first.');

  const token = newToken();
  const now = context.now();
  // Inviting somebody again replaces the earlier link.
  await context.db.batch([
    context.db
      .delete(invite)
      .where(
        and(
          eq(invite.workspaceId, input.workspaceId),
          eq(invite.email, input.email),
          isNull(invite.acceptedAt)
        )
      ),
    context.db.insert(invite).values({
      id: newId(),
      workspaceId: input.workspaceId,
      email: input.email,
      role: input.role,
      canApprove: input.role !== 'viewer' && input.canApprove,
      tokenHash: await hashToken(token),
      invitedBy: me.name,
      createdAt: new Date(now),
      expiresAt: new Date(now + config.invites.validDays * DAY)
    })
  ]);
  const url = `${context.origin}/invite/${token}`;
  const sent = await sendEmail(
    context,
    input.workspaceId,
    inviteEmail({
      to: input.email,
      from: me.name,
      workspace: place!.name,
      role: input.role,
      url
    })
  );
  // The owner can pass the link on when the email didn't go out.
  return { url, sent };
}

export async function cancelInvite(
  context: Context,
  me: Me,
  input: { workspaceId: string; inviteId: string }
) {
  await requireMember(context, me.id, input.workspaceId, 'owner');
  await context.db
    .delete(invite)
    .where(
      and(
        eq(invite.id, input.inviteId),
        eq(invite.workspaceId, input.workspaceId),
        isNull(invite.acceptedAt)
      )
    );
}

/** What the invitation page shows; an old link looks like a wrong one. */
export async function readInvite(context: Context, token: string) {
  const [found] = await context.db
    .select({
      email: invite.email,
      role: invite.role,
      invitedBy: invite.invitedBy,
      workspace: workspace.name
    })
    .from(invite)
    .innerJoin(workspace, eq(workspace.id, invite.workspaceId))
    .where(
      and(
        eq(invite.tokenHash, await hashToken(token)),
        isNull(invite.acceptedAt),
        gt(invite.expiresAt, new Date(context.now()))
      )
    );
  return found ?? null;
}

export async function acceptInvite(context: Context, me: Me, token: string) {
  const tokenHash = await hashToken(token);
  const usable = and(
    eq(invite.tokenHash, tokenHash),
    isNull(invite.acceptedAt),
    gt(invite.expiresAt, new Date(context.now()))
  );
  const [found] = await context.db.select().from(invite).where(usable);
  if (!found) throw notFound();
  if (found.email !== me.email.toLowerCase())
    throw new Refusal(
      `This invitation is for ${found.email}. Sign in with that address to accept it.`
    );
  // Only 1 request can turn it from open to accepted.
  const [mine] = await context.db
    .update(invite)
    .set({ acceptedAt: new Date(context.now()) })
    .where(usable)
    .returning({ id: invite.id });
  if (!mine) throw notFound();
  await context.db
    .insert(member)
    .values({
      workspaceId: found.workspaceId,
      userId: me.id,
      role: found.role,
      canApprove: found.canApprove,
      createdAt: new Date(context.now())
    })
    .onConflictDoNothing();
  return { workspaceId: found.workspaceId };
}

// Folders ----------------------------------------------------------------

export async function listFolders(
  context: Context,
  me: Me,
  input: { workspaceId: string }
) {
  await requireMember(context, me.id, input.workspaceId);
  return context.db
    .select({
      id: folder.id,
      name: folder.name,
      workbooks: sql<number>`(select count(*) from ${workbook} where ${workbook.folderId} = ${folder.id} and ${workbook.trashedAt} is null)`
    })
    .from(folder)
    .where(eq(folder.workspaceId, input.workspaceId))
    .orderBy(asc(sql`lower(${folder.name})`));
}

export async function createFolder(
  context: Context,
  me: Me,
  input: { workspaceId: string; name: string }
) {
  await requireMember(context, me.id, input.workspaceId, 'editor');
  const [many] = await context.db
    .select({ total: count() })
    .from(folder)
    .where(eq(folder.workspaceId, input.workspaceId));
  if ((many?.total ?? 0) >= 200)
    throw new Refusal('A workspace holds up to 200 folders.');
  const id = newId();
  await context.db.insert(folder).values({
    id,
    workspaceId: input.workspaceId,
    name: input.name,
    createdAt: new Date(context.now())
  });
  return { id };
}

const inFolder = (input: { workspaceId: string; folderId: string }) =>
  and(eq(folder.id, input.folderId), eq(folder.workspaceId, input.workspaceId));

export async function requireFolder(
  context: Context,
  input: { workspaceId: string; folderId: string }
) {
  const [found] = await context.db
    .select({ id: folder.id })
    .from(folder)
    .where(inFolder(input));
  if (!found) throw notFound();
}

export async function renameFolder(
  context: Context,
  me: Me,
  input: { workspaceId: string; folderId: string; name: string }
) {
  await requireMember(context, me.id, input.workspaceId, 'editor');
  await requireFolder(context, input);
  await context.db
    .update(folder)
    .set({ name: input.name })
    .where(inFolder(input));
}

/** The workbooks inside stay, outside any folder. */
export async function deleteFolder(
  context: Context,
  me: Me,
  input: { workspaceId: string; folderId: string }
) {
  await requireMember(context, me.id, input.workspaceId, 'editor');
  await requireFolder(context, input);
  await context.db.delete(folder).where(inFolder(input));
}

