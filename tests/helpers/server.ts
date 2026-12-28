import { readdirSync, readFileSync } from 'node:fs';
import { DatabaseSync, type SQLInputValue } from 'node:sqlite';
import { drizzle } from 'drizzle-orm/d1';
import { user } from '~/db/schema';
import type { SendEmailInput } from '~/lib/email';
import type { Context, Me } from '~/server/context';

/** Cloudflare's D1 interface over Node's SQLite, with foreign keys on. */
function d1(database: DatabaseSync) {
  const statement = (sql: string, values: SQLInputValue[] = []) => {
    const rows = () => {
      const prepared = database.prepare(sql);
      return prepared;
    };
    return {
      bind: (...next: SQLInputValue[]) => statement(sql, next),
      all: async () => ({
        success: true,
        meta: {},
        results: rows().all(...values)
      }),
      run: async () => ({
        success: true,
        meta: rows().run(...values),
        results: []
      }),
      raw: async () => {
        const prepared = rows();
        prepared.setReturnArrays(true);
        return prepared.all(...values);
      },
      first: async () => rows().get(...values) ?? null
    };
  };
  return {
    prepare: (sql: string) => statement(sql),
    batch: async (list: ReturnType<typeof statement>[]) => {
      database.exec('BEGIN');
      try {
        const results = [];
        for (const entry of list) results.push(await entry.all());
        database.exec('COMMIT');
        return results;
      } catch (error) {
        database.exec('ROLLBACK');
        throw error;
      }
    }
  };
}

/** The app's rules on a new database, with storage and email in memory. */
export function testServer() {
  const database = new DatabaseSync(':memory:');
  database.exec('PRAGMA foreign_keys = ON');
  for (const folder of readdirSync('drizzle').sort()) {
    const file = `drizzle/${folder}/migration.sql`;
    for (const sql of readFileSync(file, 'utf8').split('--> statement-breakpoint'))
      if (sql.trim()) database.exec(sql);
  }
  const files = new Map<string, string>();
  const uploads = new Map<string, { key: string; sent: string | null }>();
  const sent: SendEmailInput[] = [];
  let clock = Date.parse('2026-12-28T15:00:00Z');
  let count = 0;
  const context = {
    db: drizzle(d1(database) as never),
    now: () => clock,
    origin: 'https://quadrille.example',
    email: {
      send: async (message: SendEmailInput) => {
        sent.push(message);
        return { data: { id: String(sent.length) }, error: null };
      }
    },
    storage: {
      createUpload: async ({ key }: { key: string }) => {
        const id = `upload-${++count}`;
        uploads.set(id, { key, sent: null });
        return { id, url: `https://storage.example/${id}`, headers: {}, expiresAt: new Date() };
      },
      completeUpload: async (id: string) => {
        const found = uploads.get(id);
        if (!found || found.sent === null)
          throw new Error('UploadIncompleteError: nothing arrived');
        files.set(found.key, found.sent);
        uploads.delete(id);
        return { key: found.key };
      },
      get: async (key: string) =>
        files.has(key) ? { key, body: new Response(files.get(key)).body } : null,
      delete: async (keys: string | string[]) => {
        for (const key of [keys].flat()) files.delete(key);
      },
      list: async ({ prefix = '', limit = 1000 }) => ({
        objects: [...files.keys()]
          .filter((key) => key.startsWith(prefix))
          .slice(0, limit)
          .map((key) => ({ key })),
        truncated: false,
        delimitedPrefixes: []
      })
    }
  } as unknown as Context;

  return {
    context,
    files,
    sent,
    database,
    /** Moves the clock forward. */
    wait: (ms: number) => void (clock += ms),
    /** What the browser does with an upload's address. */
    put: (upload: { id: string }, contents: string) =>
      void (uploads.get(upload.id)!.sent = contents),
    async person(name: string, emailVerified = true): Promise<Me> {
      const me = {
        id: `user-${name.toLowerCase()}`,
        name,
        email: `${name.toLowerCase()}@example.com`,
        emailVerified
      };
      await context.db.insert(user).values(me);
      return me;
    }
  };
}
