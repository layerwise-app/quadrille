import { useMutation } from '@tanstack/react-query';
import { createFileRoute, Link } from '@tanstack/react-router';
import { useState } from 'react';
import { AccountPage, FormError } from '~/components/account-page';
import { Button } from '~/components/ui/button';
import { Field, Input } from '~/components/ui/field';
import { authClient } from '~/lib/auth-client';
import { onlyGuests, safePath } from '~/lib/auth-guard';
import { config } from '~/quadrille.config';
import { seo } from '~/utils/seo';

export const Route = createFileRoute('/sign-in')({
  validateSearch: (search): { next?: string } => {
    const next = safePath(search.next);
    return next ? { next } : {};
  },
  beforeLoad: ({ search }) => onlyGuests(search.next),
  head: () => seo({ title: `Sign in — ${config.name}`, noindex: true }),
  component: SignInPage
});

function SignInPage() {
  const { next } = Route.useSearch();
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const signIn = useMutation({
    mutationFn: async () => {
      const { error } = await authClient.signIn.email({ email, password });
      if (error)
        throw new Error(
          error.status === 401
            ? 'The email or the password isn’t right.'
            : (error.message ?? 'Signing in didn’t work. Try again.')
        );
    },
    onSuccess: () => window.location.assign(next ?? '/dashboard')
  });
  return (
    <AccountPage title='Sign in'>
      <form
        className='grid gap-4'
        onSubmit={(event) => {
          event.preventDefault();
          signIn.mutate();
        }}
      >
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
        <Field label='Password' htmlFor='password'>
          <Input
            id='password'
            type='password'
            autoComplete='current-password'
            required
            value={password}
            onChange={(e) => setPassword(e.target.value)}
          />
        </Field>
        <FormError>{signIn.error?.message}</FormError>
        <Button type='submit' disabled={signIn.isPending || signIn.isSuccess}>
          {signIn.isPending ? 'Signing in' : 'Sign in'}
        </Button>
        <p className='flex justify-between gap-4 text-sm text-soft'>
          <Button variant='link' asChild className='h-auto'>
            <Link to='/sign-up' search={next ? { next } : {}}>
              Create an account
            </Link>
          </Button>
          <Button variant='link' asChild className='h-auto'>
            <Link to='/forgot-password'>Forgot password</Link>
          </Button>
        </p>
      </form>
    </AccountPage>
  );
}
