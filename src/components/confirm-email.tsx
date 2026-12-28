import { useRouter } from '@tanstack/react-router';
import { useState } from 'react';
import { toast } from 'sonner';
import { authClient } from '~/lib/auth-client';
import { Button } from './ui/button';
import { Input } from './ui/field';

/** Invitations and stamp requests need an address that's really yours. */
export function ConfirmEmail({ email }: { email: string }) {
  const router = useRouter();
  const [code, setCode] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');

  const send = async () => {
    setBusy(true);
    const { error: failed } = await authClient.emailOtp.sendVerificationOtp({
      email,
      type: 'email-verification'
    });
    setBusy(false);
    toast(
      failed
        ? 'The code wasn’t sent. Try again in a minute.'
        : `A new code is on its way to ${email}.`
    );
  };

  return (
    <form
      className='flex flex-wrap items-center gap-x-3 gap-y-2 border-b bg-desk px-4 py-2 text-[13px]'
      onSubmit={async (event) => {
        event.preventDefault();
        setBusy(true);
        setError('');
        const { error: failed } = await authClient.emailOtp.verifyEmail({
          email,
          otp: code.trim()
        });
        setBusy(false);
        if (failed) setError('The code isn’t right or has expired.');
        else {
          toast('Your address is confirmed.');
          await router.invalidate();
        }
      }}
    >
      <label htmlFor='email-code' className='text-pretty'>
        Confirm your address to invite people: we sent 6 digits to {email}.
      </label>
      <Input
        id='email-code'
        inputMode='numeric'
        autoComplete='one-time-code'
        placeholder='6 digits'
        required
        pattern='\s*[0-9]{6}\s*'
        title='6 digits'
        value={code}
        aria-invalid={error ? true : undefined}
        onChange={(e) => setCode(e.target.value)}
        className='h-7 w-24'
      />
      <Button type='submit' size='sm' disabled={busy}>
        Confirm
      </Button>
      <Button variant='link' size='sm' disabled={busy} onClick={() => void send()}>
        Send a new code
      </Button>
      {error ? (
        <span role='alert' className='text-destructive'>
          {error}
        </span>
      ) : null}
    </form>
  );
}
