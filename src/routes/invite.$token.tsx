import { useMutation } from '@tanstack/react-query';
import { createFileRoute, Link } from '@tanstack/react-router';
import { AccountPage, FormError } from '~/components/account-page';
import { Button } from '~/components/ui/button';
import { signOut } from '~/lib/auth-client';
import { config } from '~/quadrille.config';
import { acceptInvite, readInvite } from '~/server/functions';
import { seo } from '~/utils/seo';

export const Route = createFileRoute('/invite/$token')({
  loader: ({ params }) => readInvite({ data: { token: params.token } }),
  head: () => ({
    ...seo({ title: `Invitation — ${config.name}`, noindex: true })
  }),
  component: InvitePage
});

const ROLE = { owner: 'an owner', editor: 'an editor', viewer: 'a viewer' };

function InvitePage() {
  const { token } = Route.useParams();
  const data = Route.useLoaderData();
  const accept = useMutation({
    mutationFn: () => acceptInvite({ data: { token } }),
    onSuccess: ({ workspaceId }) =>
      window.location.assign(`/dashboard?ws=${workspaceId}`)
  });
  if (!data?.invite)
    return (
      <AccountPage
        title='This invitation doesn’t work'
        intro={`Invitations work once and for ${config.invites.validDays} days. Ask the person who invited you for a new one.`}
      >
        <Button asChild variant='outline'>
          <Link to='/'>Go to the front page</Link>
        </Button>
      </AccountPage>
    );
  const { invite, me } = data;
  const next = { next: `/invite/${token}` };
  return (
    <AccountPage
      title={`Join ${invite.workspace}`}
      intro={`${invite.invitedBy} invited ${invite.email} as ${ROLE[invite.role]}.`}
    >
      {!me ? (
        <div className='grid gap-3'>
          <Button asChild>
            <Link to='/sign-up' search={next}>
              Create an account
            </Link>
          </Button>
          <Button asChild variant='outline'>
            <Link to='/sign-in' search={next}>
              Sign in
            </Link>
          </Button>
        </div>
      ) : me.email.toLowerCase() === invite.email ? (
        <div className='grid gap-3'>
          <FormError>{accept.error?.message}</FormError>
          <Button
            disabled={accept.isPending || accept.isSuccess}
            onClick={() => accept.mutate()}
          >
            {accept.isPending ? 'Joining' : 'Accept the invitation'}
          </Button>
        </div>
      ) : (
        <div className='grid gap-3'>
          <p className='text-sm text-pretty'>
            You’re signed in as {me.email}. Sign out, then use the invited
            address.
          </p>
          <Button
            variant='outline'
            onClick={() => void signOut().then(() => location.reload())}
          >
            Sign out
          </Button>
        </div>
      )}
    </AccountPage>
  );
}
