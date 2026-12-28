import { useMutation } from '@tanstack/react-query';
import { createFileRoute, Link } from '@tanstack/react-router';
import { useEffect, useState } from 'react';
import { AccountPage, FormError } from '~/components/account-page';
import { Button } from '~/components/ui/button';
import { Field, Input } from '~/components/ui/field';
import { track } from '~/lib/analytics';
import { authClient } from '~/lib/auth-client';
import { onlyGuests, safePath } from '~/lib/auth-guard';
import { count } from '~/lib/format';
import { config } from '~/quadrille.config';
import { seo } from '~/utils/seo';

export const Route = createFileRoute('/sign-up')({
  validateSearch: (search): { next?: string } => {
    const next = safePath(search.next);
    return next ? { next } : {};
  },
  beforeLoad: ({ search }) => onlyGuests(search.next),
  head: () =>
    seo({ title: `Create an account — ${config.name}`, noindex: true }),
  component: SignUpPage
});

function SignUpPage() {
  const { next } = Route.useSearch();
  const [name, setName] = useState('');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [here, setHere] = useState(0);

  useEffect(() => {
    void import('~/files/local-store')
      .then(({ listLocal }) => listLocal())
      .then((list) => setHere(list.length))
      .catch(() => {});
  }, []);

  const signUp = useMutation({
    mutationFn: async () => {
      const { error } = await authClient.signUp.email({
        name: name.trim(),
        email,
        password
      });
      if (error)
        throw new Error(
          error.code === 'USER_ALREADY_EXISTS_USE_ANOTHER_EMAIL' ||
          error.code === 'USER_ALREADY_EXISTS'
            ? 'This address already has an account. Sign in instead.'
            : (error.message ?? 'The account wasn’t created. Try again.')
        );
    },
    onSuccess: () => {
      track('signup_completed', { method: 'password' });
      // Workbooks in this browser are offered for upload, 1 by 1.
      window.location.assign(next ?? (here ? '/dashboard/keep' : '/dashboard'));
    }
  });

  return (
    <AccountPage
      title='Create an account'
      intro={
        here
          ? `The ${count(here, 'workbook')} in this browser ${here === 1 ? 'stays' : 'stay'}. You choose which to upload after this.`
          : 'Save workbooks in a workspace, share them, and work on them with your team.'
      }
    >
      <form
        className='grid gap-4'
        onSubmit={(event) => {
          event.preventDefault();
          signUp.mutate();
        }}
      >
        <Field label='Name' htmlFor='name' hint='Shown on your saves and stamps'>
          <Input
            id='name'
            autoComplete='name'
            required
            maxLength={80}
            value={name}
            onChange={(e) => setName(e.target.value)}
          />
        </Field>
        <Field label='Email' htmlFor='email'>
          <Input
            id='email'
            type='email'
            autoComplete='email'
            required
            value={email}
            onChange={(e) => setEmail(e.target.value)}
          />
        </Field>
        <Field label='Password' htmlFor='password' hint='At least 8 characters'>
          <Input
            id='password'
            type='password'
            autoComplete='new-password'
            minLength={8}
            maxLength={128}
            required
            aria-describedby='password-note'
            value={password}
            onChange={(e) => setPassword(e.target.value)}
          />
        </Field>
        <FormError>{signUp.error?.message}</FormError>
        <Button type='submit' disabled={signUp.isPending || signUp.isSuccess}>
          {signUp.isPending ? 'Creating the account' : 'Create account'}
        </Button>
        <p className='text-sm text-soft'>
          Have an account?{' '}
          <Button variant='link' asChild className='h-auto'>
            <Link to='/sign-in' search={next ? { next } : {}}>
              Sign in
            </Link>
          </Button>
        </p>
      </form>
    </AccountPage>
  );
}
