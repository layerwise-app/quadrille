import { redirect } from '@tanstack/react-router';
import { config } from '~/quadrille.config';
import { getAuthSession } from './auth.functions';

/** Only paths on this site, so a link can't send people elsewhere. */
export const safePath = (value: unknown): string | undefined =>
  typeof value === 'string' && /^\/(?![/\\])[^\\]*$/.test(value)
    ? value
    : undefined;

/** For sign-in pages: people who are signed in go on to where they wanted. */
export async function onlyGuests(next: string | undefined): Promise<void> {
  if (!config.features.accounts) throw redirect({ to: '/' });
  if (await getAuthSession()) throw redirect({ href: next ?? '/dashboard' });
}

export async function requireSession(path: string) {
  if (!config.features.accounts) throw redirect({ to: '/' });
  const session = await getAuthSession();
  if (!session)
    throw redirect({
      to: '/sign-in',
      search: path === '/dashboard' ? {} : { next: path }
    });
  return session.user;
}
