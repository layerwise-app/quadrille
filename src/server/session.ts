import { getRequestHeaders, getRequestUrl } from '@tanstack/react-start/server';
import { env } from 'cloudflare:workers';
import { db } from '~/db';
import { auth } from '~/lib/auth';
import type { Context, Me } from './context';
import { steadyStorage } from './steady';

/** The real database, storage, and email for the rules in this folder. */
export const serverContext = (): Context => ({
  db,
  storage: steadyStorage(env.STORAGE),
  email: env.EMAIL,
  now: Date.now,
  origin: getRequestUrl().origin
});

export async function currentUser(): Promise<Me | null> {
  const session = await auth.api.getSession({ headers: getRequestHeaders() });
  if (!session || session.user.banned) return null;
  const { id, name, email, emailVerified } = session.user;
  return { id, name, email, emailVerified };
}
