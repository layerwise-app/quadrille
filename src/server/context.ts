import type { DrizzleD1Database } from 'drizzle-orm/d1';
import type { ProjectEmailRpc } from '~/lib/email';
import type { ProjectStorageRpc } from '~/lib/storage';

/**
 * What the rules in this folder work with. They get it as an argument, so
 * the tests run them against a real SQLite database.
 */
export type Context = {
  db: DrizzleD1Database;
  storage: Pick<
    ProjectStorageRpc,
    'createUpload' | 'completeUpload' | 'get' | 'delete' | 'list' | 'usage'
  >;
  email: ProjectEmailRpc;
  now: () => number;
  /** Such as https://quadrille.example, for links in emails */
  origin: string;
};

export type Me = {
  id: string;
  name: string;
  email: string;
  emailVerified: boolean;
};

/** A rule said no, and the message can be shown to the person. */
export class Refusal extends Error {
  override name = 'Refusal';
}

/**
 * The only answer to somebody without access, whether or not the thing
 * exists.
 */
export const notFound = () =>
  new Refusal('This doesn’t exist, or you don’t have access to it.');

export async function hashToken(token: string): Promise<string> {
  const bytes = await crypto.subtle.digest(
    'SHA-256',
    new TextEncoder().encode(token)
  );
  return Array.from(new Uint8Array(bytes), (b) =>
    b.toString(16).padStart(2, '0')
  ).join('');
}
