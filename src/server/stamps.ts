import { and, asc, eq, ne } from 'drizzle-orm';
import { member, stamp, user } from '~/db/schema';
import { newId } from '~/lib/ids';
import { config } from '~/quadrille.config';
import { rangeName, type Range } from '~/xlsx/refs';
import { requireWorkbook } from './access';
import { notFound, Refusal, type Context, type Me } from './context';
import { sendEmail, stampEmail } from './mail';

const on = () => {
  if (!config.features.stamps) throw notFound();
};

/** Who can be asked for a stamp in a workbook's workspace. */
export async function listApprovers(
  context: Context,
  me: Me,
  input: { id: string }
) {
  on();
  const { workbook: book } = await requireWorkbook(context, me.id, input.id);
  return context.db
    .select({ id: user.id, name: user.name })
    .from(member)
    .innerJoin(user, eq(user.id, member.userId))
    .where(
      and(
        eq(member.workspaceId, book.workspaceId),
        eq(member.canApprove, true),
        ne(member.role, 'viewer')
      )
    )
    .orderBy(asc(user.name));
}

export async function requestStamp(
  context: Context,
  me: Me,
  input: {
    id: string;
    sheetId: string;
    range: Range;
    /** Such as Budget!B4:C21, for the email */
    rangeName: string;
    approverId: string | null;
  }
) {
  on();
  const { workbook: book } = await requireWorkbook(
    context,
    me.id,
    input.id,
    'editor'
  );
  const approvers = await listApprovers(context, me, input);
  const approver = input.approverId
    ? approvers.find((a) => a.id === input.approverId)
    : null;
  if (input.approverId && !approver)
    throw new Refusal('This person can’t approve ranges in this workspace.');
  const known = await context.db
    .select({
      sheetId: stamp.sheetId,
      range: stamp.range,
      stampedAt: stamp.stampedAt
    })
    .from(stamp)
    .where(eq(stamp.workbookId, book.id));
  if (known.length >= 200)
    throw new Refusal('A workbook holds up to 200 stamps.');
  if (
    known.some(
      (s) =>
        !s.stampedAt &&
        s.sheetId === input.sheetId &&
        rangeName(s.range) === rangeName(input.range)
    )
  )
    throw new Refusal('This range is waiting for a stamp already.');
  const id = newId();
  await context.db.insert(stamp).values({
    id,
    workbookId: book.id,
    sheetId: input.sheetId,
    range: input.range,
    approverId: approver?.id ?? null,
    approverName: approver?.name ?? '',
    requestedBy: me.name,
    requestedAt: new Date(context.now())
  });
  let sent = 0;
  if (me.emailVerified) {
    const asked = (approver ? [approver] : approvers)
      .filter((a) => a.id !== me.id)
      .slice(0, 5);
    for (const { id: userId, name } of asked) {
      const [person] = await context.db
        .select({ email: user.email })
        .from(user)
        .where(eq(user.id, userId));
      const went =
        person &&
        (await sendEmail(
          context,
          book.workspaceId,
          stampEmail({
            to: person.email,
            name,
            from: me.name,
            workbook: book.name,
            range: input.rangeName,
            url: `${context.origin}/dashboard/w/${book.id}`
          })
        ));
      if (went) sent++;
    }
  }
  return { id, sent };
}

async function requireStamp(
  context: Context,
  me: Me,
  input: { id: string; stampId: string }
) {
  on();
  const access = await requireWorkbook(context, me.id, input.id, 'editor');
  const [found] = await context.db
    .select()
    .from(stamp)
    .where(and(eq(stamp.id, input.stampId), eq(stamp.workbookId, input.id)));
  if (!found) throw notFound();
  const mayApprove =
    access.canApprove && (!found.approverId || found.approverId === me.id);
  return { ...access, stamp: found, mayApprove };
}

/** Stamps what's saved now; numbers that changed meanwhile aren't approved. */
export async function approveStamp(
  context: Context,
  me: Me,
  input: { id: string; stampId: string; revision: number; fingerprint: string }
) {
  const { workbook: book, mayApprove } = await requireStamp(context, me, input);
  if (!mayApprove)
    throw new Refusal('Somebody else has to approve this range.');
  if (book.revision !== input.revision)
    throw new Refusal(
      'The workbook changed while you were looking. Check the range again, then stamp it.'
    );
  const stampedAt = new Date(context.now());
  await context.db
    .update(stamp)
    .set({
      stampedBy: me.name,
      stampedAt,
      fingerprint: input.fingerprint
    })
    .where(eq(stamp.id, input.stampId));
  return { stampedAt: stampedAt.getTime() };
}

/** A given stamp can only be removed by somebody who could have given it. */
export async function removeStamp(
  context: Context,
  me: Me,
  input: { id: string; stampId: string }
) {
  const found = await requireStamp(context, me, input);
  if (found.stamp.stampedAt && !found.mayApprove && found.role !== 'owner')
    throw new Refusal('Only an approver or an owner can remove this stamp.');
  await context.db.delete(stamp).where(eq(stamp.id, input.stampId));
}
