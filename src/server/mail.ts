import { and, eq, lt, sql } from 'drizzle-orm';
import { emailCount, type Role } from '~/db/schema';
import type { SendEmailInput } from '~/lib/email';
import { config } from '~/quadrille.config';
import type { Context } from './context';

const escapeHtml = (value: string) =>
  value.replace(/[&<>"']/g, (char) => `&#${char.charCodeAt(0)};`);

/**
 * Sends 1 email if the workspace has any left today. Returns whether it went
 * out; what the person was doing goes on either way.
 */
export async function sendEmail(
  { db, email, now }: Context,
  workspaceId: string,
  message: SendEmailInput
): Promise<boolean> {
  const day = new Date(now()).toISOString().slice(0, 10);
  try {
    await db
      .delete(emailCount)
      .where(
        and(eq(emailCount.workspaceId, workspaceId), lt(emailCount.day, day))
      );
    // Counts first, in 1 statement, so that the limit can't be raced past.
    const [counted] = await db
      .insert(emailCount)
      .values({ workspaceId, day, count: 1 })
      .onConflictDoUpdate({
        target: [emailCount.workspaceId, emailCount.day],
        set: { count: sql`${emailCount.count} + 1` },
        setWhere: lt(emailCount.count, config.email.perWorkspacePerDay)
      })
      .returning({ count: emailCount.count });
    if (!counted) return false;
    const { error } = await email.send(message);
    if (error) console.warn(`[email] ${error.code}: ${error.message}`);
    return !error;
  } catch (error) {
    console.warn('[email] not sent', error);
    return false;
  }
}

/** Every email looks like a slip of the same paper. */
function letter(lines: string[], button: { label: string; url: string }, end: string) {
  const { paper, ink, inkSoft, line, margin, pen } = config.colors.light;
  const html = `<!doctype html><html lang="en"><body style="margin:0;padding:32px 16px;background:#f1f3fa;font-family:Arial,Helvetica,sans-serif;color:${ink}"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:520px;margin:0 auto;background:${paper};border:1px solid ${line}"><tr><td style="width:28px;border-right:2px solid ${margin}"></td><td style="padding:28px 28px 32px"><p style="margin:0 0 20px;font-family:Georgia,serif;font-size:20px">${escapeHtml(config.name)}</p>${lines
    .map(
      (text) =>
        `<p style="margin:0 0 14px;font-size:15px;line-height:1.5">${escapeHtml(text)}</p>`
    )
    .join('')}<p style="margin:22px 0"><a href="${escapeHtml(button.url)}" style="display:inline-block;padding:10px 18px;background:${pen};color:#ffffff;text-decoration:none;font-size:15px;font-weight:bold;border-radius:3px">${escapeHtml(button.label)}</a></p><p style="margin:0;font-size:13px;line-height:1.5;color:${inkSoft}">${escapeHtml(end)}</p></td></tr></table></body></html>`;
  const text = [config.name, ...lines, `${button.label}: ${button.url}`, end].join(
    '\n\n'
  );
  return { html, text };
}

/** Subjects are 1 line. */
const subject = (text: string) => text.replace(/\s+/g, ' ').slice(0, 200);

const MAY: Record<Role, string> = {
  owner: 'You’ll be an owner: you can change workbooks, invite people, and manage the workspace.',
  editor: 'You’ll be able to look at its workbooks and change them.',
  viewer: 'You’ll be able to look at its workbooks.'
};

export function inviteEmail(input: {
  to: string;
  from: string;
  workspace: string;
  role: Role;
  url: string;
}): SendEmailInput {
  return {
    to: input.to,
    subject: subject(`${input.from} invited you to ${input.workspace}`),
    ...letter(
      [
        `${input.from} invited you to the workspace “${input.workspace}”.`,
        MAY[input.role]
      ],
      { label: 'Accept the invitation', url: input.url },
      `The link works once, for ${input.to}, and for ${config.invites.validDays} days. If you don’t know ${input.from}, you can ignore this email.`
    )
  };
}

export function stampEmail(input: {
  to: string;
  name: string;
  from: string;
  workbook: string;
  range: string;
  url: string;
}): SendEmailInput {
  return {
    to: input.to,
    subject: subject(`${input.from} asks for your stamp on ${input.workbook}`),
    ...letter(
      [
        `Hello ${input.name},`,
        `${input.from} asks you to approve ${input.range} in “${input.workbook}”.`,
        'Look the numbers over, then stamp the range or answer in person. A stamped range is locked.'
      ],
      { label: 'Open the workbook', url: input.url },
      'You get this email because you can approve ranges in this workspace.'
    )
  };
}
