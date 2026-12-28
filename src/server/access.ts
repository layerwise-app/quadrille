import { and, eq, isNull } from 'drizzle-orm';
import { link, member, workbook, type Role } from '~/db/schema';
import { config } from '~/quadrille.config';
import { Refusal, notFound, type Context } from './context';

const RANK: Record<Role, number> = { viewer: 0, editor: 1, owner: 2 };

/** The membership behind every request, read again each time. */
export async function requireMember(
  { db }: Context,
  userId: string,
  workspaceId: string,
  least: Role = 'viewer'
) {
  const [found] = await db
    .select({ role: member.role, canApprove: member.canApprove })
    .from(member)
    .where(and(eq(member.workspaceId, workspaceId), eq(member.userId, userId)));
  if (!found) throw notFound();
  if (RANK[found.role] < RANK[least])
    throw new Refusal(
      least === 'owner'
        ? 'Only an owner can do this.'
        : 'You can look at this workbook but not change it.'
    );
  return found;
}

/** A workbook and what this person may do with it. */
export async function requireWorkbook(
  context: Context,
  userId: string,
  workbookId: string,
  least: Role = 'viewer',
  { trashed = false } = {}
) {
  const [found] = await context.db
    .select({ workbook, role: member.role, canApprove: member.canApprove })
    .from(workbook)
    .innerJoin(
      member,
      and(
        eq(member.workspaceId, workbook.workspaceId),
        eq(member.userId, userId)
      )
    )
    .where(eq(workbook.id, workbookId));
  if (!found || (found.workbook.trashedAt && !trashed)) throw notFound();
  if (RANK[found.role] < RANK[least])
    throw new Refusal('You can look at this workbook but not change it.');
  return found;
}

/** The workbook behind a link that's on, or nothing at all. */
export async function requireLink({ db }: Context, token: string) {
  if (!config.features.shareLinks) throw notFound();
  const [found] = await db
    .select({ workbook, canDownload: link.canDownload })
    .from(link)
    .innerJoin(workbook, eq(workbook.id, link.workbookId))
    .where(and(eq(link.token, token), isNull(workbook.trashedAt)));
  if (!found) throw notFound();
  return found;
}
