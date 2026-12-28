import { useQuery, useQueryClient } from '@tanstack/react-query';
import { createFileRoute } from '@tanstack/react-router';
import { useState } from 'react';
import { toast } from 'sonner';
import { AppFrame, LedgerRow } from '~/components/app-frame';
import { ConfirmEmail } from '~/components/confirm-email';
import { SureDialog } from '~/components/small-dialogs';
import { Button } from '~/components/ui/button';
import { Field, Input, Select } from '~/components/ui/field';
import type { Role } from '~/db/schema';
import { longDate } from '~/lib/format';
import { config } from '~/quadrille.config';
import {
  cancelInvite,
  changeMember,
  createInvite,
  listMembers,
  removeMember
} from '~/server/functions';
import { seo } from '~/utils/seo';

export const Route = createFileRoute('/dashboard/members')({
  head: () => seo({ title: `Members — ${config.name}`, noindex: true }),
  component: MembersPage
});

const ROLES: { id: Role; label: string }[] = [
  { id: 'owner', label: 'Owner' },
  { id: 'editor', label: 'Editor' },
  { id: 'viewer', label: 'Viewer' }
];

function MembersPage() {
  const { user, workspace, workspaces } = Route.useRouteContext();
  const queries = useQueryClient();
  const isOwner = workspace.role === 'owner';
  const key = ['members', workspace.id];
  const list = useQuery({
    queryKey: key,
    queryFn: () => listMembers({ data: { workspaceId: workspace.id } })
  });
  const [removing, setRemoving] = useState<{ id: string; name: string } | null>(
    null
  );

  const act = async (what: () => Promise<unknown>, done?: string) => {
    try {
      await what();
      if (done) toast(done);
    } catch (error) {
      toast(error instanceof Error ? error.message : 'That didn’t work.');
    }
    await queries.invalidateQueries({ queryKey: key });
  };

  return (
    <AppFrame workspace={workspace} workspaces={workspaces} user={user}>
      {isOwner && !user.emailVerified ? <ConfirmEmail email={user.email} /> : null}
      <h1 className='border-b px-4 pt-4 pb-3 font-heading text-2xl md:px-6'>
        Members
      </h1>
      <LedgerRow
        title='People'
        about='Owners manage the workspace. Editors change workbooks. Viewers look.'
      >
        {list.isPending ? (
          <p role='status' className='h-24 text-sm text-soft'>
            Loading members
          </p>
        ) : list.isError ? (
          <div role='alert' className='text-sm'>
            <p>The members didn’t load.</p>
            <Button
              variant='outline'
              size='sm'
              className='mt-2'
              onClick={() => void list.refetch()}
            >
              Try again
            </Button>
          </div>
        ) : (
          <ul className='border-t text-sm'>
            {list.data.members.map((m) => (
              <li
                key={m.id}
                className='flex flex-wrap items-center gap-x-4 gap-y-2 border-b py-2.5'
              >
                <div className='min-w-40 flex-1'>
                  <p className='truncate font-medium'>
                    {m.name}
                    {m.id === user.id ? (
                      <span className='font-normal text-soft'> (you)</span>
                    ) : null}
                  </p>
                  <p className='truncate text-[13px] text-soft'>{m.email}</p>
                </div>
                {isOwner ? (
                  <>
                    <label className='flex cursor-pointer items-center gap-2 text-[13px]'>
                      <input
                        type='checkbox'
                        className='size-4 accent-(--pen)'
                        checked={m.canApprove && m.role !== 'viewer'}
                        disabled={m.role === 'viewer'}
                        onChange={(e) =>
                          void act(() =>
                            changeMember({
                              data: {
                                workspaceId: workspace.id,
                                userId: m.id,
                                role: m.role,
                                canApprove: e.target.checked
                              }
                            })
                          )
                        }
                      />
                      Can stamp
                    </label>
                    <Select
                      aria-label={`Role of ${m.name}`}
                      className='h-8 w-28'
                      value={m.role}
                      onChange={(e) =>
                        void act(() =>
                          changeMember({
                            data: {
                              workspaceId: workspace.id,
                              userId: m.id,
                              role: e.target.value as Role,
                              canApprove: m.canApprove
                            }
                          })
                        )
                      }
                    >
                      {ROLES.map((r) => (
                        <option key={r.id} value={r.id}>
                          {r.label}
                        </option>
                      ))}
                    </Select>
                  </>
                ) : (
                  <p className='text-[13px] text-soft'>
                    {ROLES.find((r) => r.id === m.role)!.label}
                    {m.canApprove ? ', can stamp' : ''}
                  </p>
                )}
                {isOwner || m.id === user.id ? (
                  <Button
                    variant='ghost'
                    size='sm'
                    onClick={() => setRemoving({ id: m.id, name: m.name })}
                  >
                    {m.id === user.id ? 'Leave' : 'Remove'}
                  </Button>
                ) : null}
              </li>
            ))}
          </ul>
        )}
      </LedgerRow>
      {isOwner ? (
        <LedgerRow
          title='Invite somebody'
          about={`An invitation works once, for ${config.invites.validDays} days.`}
        >
          <InviteForm
            workspaceId={workspace.id}
            disabled={!user.emailVerified}
            onDone={() => queries.invalidateQueries({ queryKey: key })}
          />
          {list.data?.invites.length ? (
            <ul className='mt-6 border-t text-sm' aria-label='Open invitations'>
              {list.data.invites.map((i) => {
                const expired = new Date(i.expiresAt).getTime() < Date.now();
                return (
                  <li
                    key={i.id}
                    className='flex flex-wrap items-center gap-x-4 gap-y-1 border-b py-2.5'
                  >
                    <div className='min-w-40 flex-1'>
                      <p className='truncate'>{i.email}</p>
                      <p className='text-[13px] text-soft'>
                        {ROLES.find((r) => r.id === i.role)!.label},{' '}
                        {expired
                          ? 'expired'
                          : `works until ${longDate(new Date(i.expiresAt))}`}
                      </p>
                    </div>
                    <Button
                      variant='ghost'
                      size='sm'
                      onClick={() =>
                        void act(() =>
                          cancelInvite({
                            data: { workspaceId: workspace.id, inviteId: i.id }
                          })
                        )
                      }
                    >
                      Cancel the invitation
                    </Button>
                  </li>
                );
              })}
            </ul>
          ) : null}
        </LedgerRow>
      ) : null}
      {removing ? (
        <SureDialog
          title={
            removing.id === user.id
              ? `Leave “${workspace.name}”?`
              : `Remove ${removing.name}?`
          }
          message={
            removing.id === user.id
              ? 'You won’t see its workbooks any more. An owner can invite you again.'
              : 'They won’t see this workspace any more. Their workbooks and stamps stay.'
          }
          action={removing.id === user.id ? 'Leave' : 'Remove'}
          onClose={() => setRemoving(null)}
          onSure={async () => {
            await act(async () => {
              await removeMember({
                data: { workspaceId: workspace.id, userId: removing.id }
              });
              if (removing.id === user.id) window.location.assign('/dashboard');
            });
          }}
        />
      ) : null}
    </AppFrame>
  );
}

function InviteForm({
  workspaceId,
  disabled,
  onDone
}: {
  workspaceId: string;
  disabled: boolean;
  onDone: () => Promise<void>;
}) {
  const [email, setEmail] = useState('');
  const [role, setRole] = useState<Role>('editor');
  const [canApprove, setCanApprove] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const [made, setMade] = useState<{
    email: string;
    url: string;
    sent: boolean;
  } | null>(null);
  return (
    <form
      className='grid gap-4'
      onSubmit={async (event) => {
        event.preventDefault();
        setBusy(true);
        setError('');
        try {
          const result = await createInvite({
            data: { workspaceId, email, role, canApprove }
          });
          setMade({ email, ...result });
          setEmail('');
          await onDone();
        } catch (cause) {
          setError(cause instanceof Error ? cause.message : 'That didn’t work.');
        }
        setBusy(false);
      }}
    >
      <div className='grid gap-4 sm:grid-cols-[1fr_8rem]'>
        <Field label='Email' htmlFor='invite-email' error={error}>
          <Input
            id='invite-email'
            type='email'
            required
            disabled={disabled}
            value={email}
            onChange={(e) => setEmail(e.target.value)}
          />
        </Field>
        <Field label='Role' htmlFor='invite-role'>
          <Select
            id='invite-role'
            disabled={disabled}
            value={role}
            onChange={(e) => setRole(e.target.value as Role)}
          >
            {ROLES.map((r) => (
              <option key={r.id} value={r.id}>
                {r.label}
              </option>
            ))}
          </Select>
        </Field>
      </div>
      <div className='flex flex-wrap items-center justify-between gap-3'>
        <label className='flex cursor-pointer items-center gap-2 text-sm'>
          <input
            type='checkbox'
            className='size-4 accent-(--pen)'
            disabled={disabled || role === 'viewer'}
            checked={canApprove && role !== 'viewer'}
            onChange={(e) => setCanApprove(e.target.checked)}
          />
          Can stamp ranges
        </label>
        <Button type='submit' disabled={disabled || busy}>
          Invite
        </Button>
      </div>
      {disabled ? (
        <p className='text-[13px] text-soft'>
          Confirm your own address first, with the code at the top of the page.
        </p>
      ) : null}
      {made ? (
        <div role='status' className='grid gap-2 border bg-desk p-3 text-[13px]'>
          <p>
            {made.sent
              ? `The invitation is on its way to ${made.email}. You can also send this link yourself:`
              : `The email to ${made.email} didn’t go out. Send this link yourself:`}
          </p>
          <div className='flex gap-2'>
            <Input
              readOnly
              aria-label='Invitation link'
              value={made.url}
              onFocus={(e) => e.target.select()}
              className='h-8'
            />
            <Button
              variant='outline'
              size='sm'
              className='h-8'
              onClick={() =>
                void navigator.clipboard
                  .writeText(made.url)
                  .then(() => toast('The link is copied.'))
              }
            >
              Copy
            </Button>
          </div>
        </div>
      ) : null}
    </form>
  );
}
