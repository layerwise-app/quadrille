import { createFileRoute, useRouter } from '@tanstack/react-router';
import { useState } from 'react';
import { toast } from 'sonner';
import { FormError } from '~/components/account-page';
import { AppFrame, LedgerRow } from '~/components/app-frame';
import { ConfirmEmail } from '~/components/confirm-email';
import { SureDialog } from '~/components/small-dialogs';
import { Button } from '~/components/ui/button';
import { Field, Input } from '~/components/ui/field';
import { authClient } from '~/lib/auth-client';
import { config } from '~/quadrille.config';
import { deleteWorkspace, renameWorkspace } from '~/server/functions';
import { seo } from '~/utils/seo';

export const Route = createFileRoute('/dashboard/settings')({
  head: () => seo({ title: `Settings — ${config.name}`, noindex: true }),
  component: SettingsPage
});

function SettingsPage() {
  const { user, workspace, workspaces } = Route.useRouteContext();
  const router = useRouter();
  const [deleting, setDeleting] = useState(false);
  const isOwner = workspace.role === 'owner';
  return (
    <AppFrame workspace={workspace} workspaces={workspaces} user={user}>
      {!user.emailVerified ? <ConfirmEmail email={user.email} /> : null}
      <h1 className='border-b px-4 pt-4 pb-3 font-heading text-2xl md:px-6'>
        Settings
      </h1>
      <LedgerRow title='Workspace' about='What members see at the top'>
        <SaveName
          key={workspace.id}
          id='workspace-name'
          label='Workspace name'
          name={workspace.name}
          disabled={!isOwner}
          hint={isOwner ? undefined : 'An owner can change this.'}
          onSave={async (name) => {
            await renameWorkspace({ data: { workspaceId: workspace.id, name } });
            await router.invalidate();
          }}
        />
      </LedgerRow>
      <LedgerRow title='Your name' about='On your saves, notes, and stamps from now on'>
        <SaveName
          id='user-name'
          label='Name'
          name={user.name}
          onSave={async (name) => {
            const { error } = await authClient.updateUser({ name });
            if (error) throw new Error('The name wasn’t changed. Try again.');
            await router.invalidate();
          }}
        />
      </LedgerRow>
      <LedgerRow title='Password' about='Other devices are signed out'>
        <PasswordForm />
      </LedgerRow>
      {isOwner ? (
        <LedgerRow
          title='Delete the workspace'
          about='Every workbook, version, and file in it goes too.'
        >
          <Button variant='danger' onClick={() => setDeleting(true)}>
            Delete “{workspace.name}”
          </Button>
        </LedgerRow>
      ) : null}
      <LedgerRow
        title='Delete your account'
        about='Workspaces that only you use are deleted with their files.'
      >
        <DeleteAccount />
      </LedgerRow>
      {deleting ? (
        <SureDialog
          title={`Delete “${workspace.name}”?`}
          message='All of its workbooks, versions, stamps, and files are deleted for every member. This can’t be undone.'
          typed={workspace.name}
          action='Delete the workspace'
          onClose={() => setDeleting(false)}
          onSure={async () => {
            try {
              await deleteWorkspace({
                data: { workspaceId: workspace.id, name: workspace.name }
              });
              window.location.assign('/dashboard');
            } catch (error) {
              toast(error instanceof Error ? error.message : 'That didn’t work.');
            }
          }}
        />
      ) : null}
    </AppFrame>
  );
}

function SaveName({
  id,
  label,
  name: before,
  hint,
  disabled,
  onSave
}: {
  id: string;
  label: string;
  name: string;
  hint?: string;
  disabled?: boolean;
  onSave: (name: string) => Promise<void>;
}) {
  const [name, setName] = useState(before);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  return (
    <form
      className='flex flex-wrap items-end gap-3'
      onSubmit={async (event) => {
        event.preventDefault();
        setBusy(true);
        setError('');
        try {
          await onSave(name.trim());
          toast('Saved.');
        } catch (cause) {
          setError(cause instanceof Error ? cause.message : 'That didn’t work.');
        }
        setBusy(false);
      }}
    >
      <div className='min-w-52 flex-1'>
        <Field label={label} htmlFor={id} hint={hint} error={error}>
          <Input
            id={id}
            required
            maxLength={80}
            disabled={disabled}
            value={name}
            onChange={(e) => setName(e.target.value)}
          />
        </Field>
      </div>
      {disabled ? null : (
        <Button
          type='submit'
          variant='outline'
          disabled={busy || !name.trim() || name.trim() === before}
        >
          Save
        </Button>
      )}
    </form>
  );
}

function PasswordForm() {
  const [current, setCurrent] = useState('');
  const [next, setNext] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  return (
    <form
      className='grid items-start gap-4 sm:grid-cols-2'
      onSubmit={async (event) => {
        event.preventDefault();
        setBusy(true);
        setError('');
        const { error: failed } = await authClient.changePassword({
          currentPassword: current,
          newPassword: next,
          revokeOtherSessions: true
        });
        setBusy(false);
        if (failed) {
          setError('The current password isn’t right.');
          return;
        }
        setCurrent('');
        setNext('');
        toast('Your password is changed.');
      }}
    >
      <Field label='Current password' htmlFor='current-password' error={error}>
        <Input
          id='current-password'
          type='password'
          autoComplete='current-password'
          required
          value={current}
          onChange={(e) => setCurrent(e.target.value)}
        />
      </Field>
      <Field label='New password' htmlFor='new-password' hint='At least 8 characters'>
        <Input
          id='new-password'
          type='password'
          autoComplete='new-password'
          required
          minLength={8}
          maxLength={128}
          value={next}
          onChange={(e) => setNext(e.target.value)}
        />
      </Field>
      <Button
        type='submit'
        variant='outline'
        className='justify-self-start'
        disabled={busy}
      >
        Change password
      </Button>
    </form>
  );
}

function DeleteAccount() {
  const [asking, setAsking] = useState(false);
  const [password, setPassword] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  if (!asking)
    return (
      <Button variant='danger' onClick={() => setAsking(true)}>
        Delete your account
      </Button>
    );
  return (
    <form
      className='grid max-w-sm gap-3'
      onSubmit={async (event) => {
        event.preventDefault();
        setBusy(true);
        setError('');
        const { error: failed } = await authClient.deleteUser({ password });
        if (failed) {
          setBusy(false);
          setError(
            failed.code === 'INVALID_PASSWORD'
              ? 'The password isn’t right.'
              : (failed.message ?? 'That didn’t work.')
          );
          return;
        }
        window.location.assign('/');
      }}
    >
      <Field label='Your password' htmlFor='delete-password'>
        <Input
          id='delete-password'
          type='password'
          autoComplete='current-password'
          autoFocus
          required
          value={password}
          onChange={(e) => setPassword(e.target.value)}
        />
      </Field>
      <FormError>{error}</FormError>
      <div className='flex gap-2'>
        <Button type='submit' variant='danger' disabled={busy}>
          Delete it for good
        </Button>
        <Button variant='outline' onClick={() => setAsking(false)}>
          Cancel
        </Button>
      </div>
    </form>
  );
}
