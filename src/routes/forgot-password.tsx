import { useMutation } from '@tanstack/react-query';
import { createFileRoute, Link } from '@tanstack/react-router';
import { useState } from 'react';
import { AccountPage, FormError } from '~/components/account-page';
import { Button } from '~/components/ui/button';
import { Field, Input } from '~/components/ui/field';
import { authClient } from '~/lib/auth-client';
import { config } from '~/quadrille.config';
import { seo } from '~/utils/seo';

export const Route = createFileRoute('/forgot-password')({
  head: () =>
    seo({ title: `Reset your password — ${config.name}`, noindex: true }),
  component: ForgotPasswordPage
});

function ForgotPasswordPage() {
  const [email, setEmail] = useState('');
  const [otp, setOtp] = useState('');
  const [password, setPassword] = useState('');

  const request = useMutation({
    mutationFn: async () => {
      const { error } = await authClient.emailOtp.requestPasswordReset({
        email
      });
      if (error) throw new Error('The code wasn’t sent. Try again in a minute.');
    }
  });
  const reset = useMutation({
    mutationFn: async () => {
      const { error } = await authClient.emailOtp.resetPassword({
        email,
        otp: otp.trim(),
        password
      });
      if (error)
        throw new Error(
          'The code isn’t right or has expired. Check it, or send a new one.'
        );
    }
  });

  if (reset.isSuccess)
    return (
      <AccountPage
        title='Password changed'
        intro='Sign in with the new password.'
      >
        <Button asChild className='w-full'>
          <Link to='/sign-in'>Sign in</Link>
        </Button>
      </AccountPage>
    );

  if (!request.isSuccess)
    return (
      <AccountPage
        title='Reset your password'
        intro='We’ll email you a code with 6 digits.'
      >
        <form
          className='grid gap-4'
          onSubmit={(event) => {
            event.preventDefault();
            request.mutate();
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
          <FormError>{request.error?.message}</FormError>
          <Button type='submit' disabled={request.isPending}>
            {request.isPending ? 'Sending the code' : 'Send the code'}
          </Button>
          <Button variant='link' asChild className='h-auto justify-self-start'>
            <Link to='/sign-in'>Back to sign in</Link>
          </Button>
        </form>
      </AccountPage>
    );

  return (
    <AccountPage
      title='Enter the code'
      intro={`If ${email} has an account, a code is on its way. It works for 5 minutes and 3 tries.`}
    >
      <form
        className='grid gap-4'
        onSubmit={(event) => {
          event.preventDefault();
          reset.mutate();
        }}
      >
        <Field label='Code' htmlFor='code'>
          <Input
            id='code'
            inputMode='numeric'
            autoComplete='one-time-code'
            pattern='\s*[0-9]{6}\s*'
            title='6 digits'
            required
            value={otp}
            onChange={(e) => setOtp(e.target.value)}
            className='tracking-[0.3em]'
          />
        </Field>
        <Field label='New password' htmlFor='password' hint='At least 8 characters'>
          <Input
            id='password'
            type='password'
            autoComplete='new-password'
            minLength={8}
            maxLength={128}
            required
            value={password}
            onChange={(e) => setPassword(e.target.value)}
          />
        </Field>
        <FormError>{reset.error?.message}</FormError>
        <Button type='submit' disabled={reset.isPending}>
          {reset.isPending ? 'Changing the password' : 'Change password'}
        </Button>
        <Button
          variant='link'
          className='h-auto justify-self-start'
          onClick={() => {
            setOtp('');
            reset.reset();
            request.reset();
          }}
        >
          Send a new code
        </Button>
      </form>
    </AccountPage>
  );
}
