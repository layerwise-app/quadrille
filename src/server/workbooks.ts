import { and, asc, count, desc, eq, inArray, isNotNull, isNull, lt, sql } from 'drizzle-orm';
import {
  folder,
  link,
  stamp,
  star,
  user,
  version,
  workbook
} from '~/db/schema';
import { isOwnId, newId, newToken } from '~/lib/ids';
import { config } from '~/quadrille.config';
import type { Range } from '~/xlsx/refs';
import { requireLink, requireMember, requireWorkbook } from './access';
import { notFound, Refusal, type Context, type Me } from './context';
import { dropOldUploads, dropUnused, finishUpload, startUpload } from './files';
import { requireFolder } from './workspaces';

const DAY = 86_400_000;
const HOUR = 3_600_000;

// The list ---------------------------------------------------------------

export type ListInput = {
  workspaceId: string;
  view: 'all' | 'starred' | 'trash';
  folderId: string | null;
  search: string;
  sort: 'name' | 'owner' | 'updated';
  direction: 'asc' | 'desc';
  page: number;
};

export async function listWorkbooks(context: Context, me: Me, input: ListInput) {
  const { db } = context;
  await requireMember(context, me.id, input.workspaceId);
  await emptyOldTrash(context, input.workspaceId);
  const pattern = `%${input.search.trim().replace(/[\\%_]/g, '\\$&')}%`;
  const where = and(
    eq(workbook.workspaceId, input.workspaceId),
    input.view === 'trash'
      ? isNotNull(workbook.trashedAt)
      : isNull(workbook.trashedAt),
    input.view === 'starred' ? isNotNull(star.userId) : undefined,
    // A search looks in every folder.
    input.view === 'all' && !input.search.trim() && input.folderId
      ? eq(workbook.folderId, input.folderId)
      : undefined,
    input.search.trim()
      ? sql`${workbook.name} like ${pattern} escape '\\'`
      : undefined
  );
  const by = {
    name: sql`lower(${workbook.name})`,
    owner: sql`lower(${user.name})`,
    updated: input.view === 'trash' ? workbook.trashedAt : workbook.updatedAt
  }[input.sort];
  const mine = and(eq(star.workbookId, workbook.id), eq(star.userId, me.id));
  const size = config.lists.pageSize;
  const [rows, [all]] = await Promise.all([
    db
      .select({
        id: workbook.id,
        name: workbook.name,
        folderId: workbook.folderId,
        folder: folder.name,
        owner: user.name,
        updatedAt: workbook.updatedAt,
        updatedBy: workbook.updatedBy,
        trashedAt: workbook.trashedAt,
        size: workbook.size,
        starred: sql<number>`${star.userId} is not null`,
        shared: sql<number>`exists (select 1 from ${link} where ${link.workbookId} = ${workbook.id})`
      })
      .from(workbook)
      .leftJoin(user, eq(user.id, workbook.ownerId))
      .leftJoin(folder, eq(folder.id, workbook.folderId))
      .leftJoin(star, mine)
      .where(where)
      .orderBy(
        input.direction === 'asc' ? asc(by!) : desc(by!),
        asc(workbook.id)
      )
      .limit(size)
      .offset(input.page * size),
    db
      .select({ total: count() })
      .from(workbook)
      .leftJoin(star, mine)
      .where(where)
  ]);
  return {
    rows: rows.map((r) => ({ ...r, starred: !!r.starred, shared: !!r.shared })),
    total: all?.total ?? 0,
    pageSize: size
  };
}

/**
 * Trash empties itself when somebody opens a list, because not every
 * published app has scheduled jobs.
 */
async function emptyOldTrash(context: Context, workspaceId: string) {
  const before = new Date(context.now() - config.trash.keepDays * DAY);
  const old = await context.db
    .select({ id: workbook.id })
    .from(workbook)
    .where(
      and(
        eq(workbook.workspaceId, workspaceId),
        isNotNull(workbook.trashedAt),
        lt(workbook.trashedAt, before)
      )
    )
    .limit(20);
  if (old.length) await deleteForGood(context, old.map((o) => o.id));
  await dropOldUploads(context, workspaceId);
}

async function deleteForGood(context: Context, ids: string[]) {
  const books = await context.db
    .select({ key: workbook.key, original: workbook.originalKey })
    .from(workbook)
    .where(inArray(workbook.id, ids));
  const versions = await context.db
    .select({ key: version.key })
    .from(version)
    .where(inArray(version.workbookId, ids));
  await context.db.delete(workbook).where(inArray(workbook.id, ids));
  await dropUnused(context, [
    ...books.flatMap((b) => [b.key, b.original]),
    ...versions.map((v) => v.key)
  ]);
}

export async function trashWorkbook(
  context: Context,
  me: Me,
  input: { id: string; trashed: boolean }
) {
  await requireWorkbook(context, me.id, input.id, 'editor', { trashed: true });
  await context.db
    .update(workbook)
    .set({
      trashedAt: input.trashed ? new Date(context.now()) : null,
      penUserId: null,
      penName: null,
      penToken: null,
      penUntil: null
    })
    .where(eq(workbook.id, input.id));
}

export async function deleteWorkbook(
  context: Context,
  me: Me,
  input: { id: string }
) {
  const { workbook: found } = await requireWorkbook(
    context,
    me.id,
    input.id,
    'editor',
    { trashed: true }
  );
  if (!found.trashedAt) throw new Refusal('Move the workbook to Trash first.');
  await deleteForGood(context, [input.id]);
}

export async function renameWorkbook(
  context: Context,
  me: Me,
  input: { id: string; name: string }
) {
  await requireWorkbook(context, me.id, input.id, 'editor');
  await context.db
    .update(workbook)
    .set({ name: input.name })
    .where(eq(workbook.id, input.id));
}

export async function moveWorkbook(
  context: Context,
  me: Me,
  input: { id: string; folderId: string | null }
) {
  const { workbook: found } = await requireWorkbook(
    context,
    me.id,
    input.id,
    'editor'
  );
  if (input.folderId)
    await requireFolder(context, {
      workspaceId: found.workspaceId,
      folderId: input.folderId
    });
  await context.db
    .update(workbook)
    .set({ folderId: input.folderId })
    .where(eq(workbook.id, input.id));
}

export async function starWorkbook(
  context: Context,
  me: Me,
  input: { id: string; starred: boolean }
) {
  await requireWorkbook(context, me.id, input.id);
  if (input.starred)
    await context.db
      .insert(star)
      .values({ userId: me.id, workbookId: input.id })
      .onConflictDoNothing();
  else
    await context.db
      .delete(star)
      .where(and(eq(star.userId, me.id), eq(star.workbookId, input.id)));
}

// A new workbook ---------------------------------------------------------

export type NewStamp = {
  id: string;
  sheetId: string;
  range: Range;
  approverName: string;
  requestedBy: string;
  requestedAt: number;
  stampedBy: string | null;
  stampedAt: number | null;
  fingerprint: string | null;
};

/**
 * Starts the upload of a workbook that a browser already shows under an ID
 * of its own. When an earlier try did arrive and only its answer got lost,
 * this says so instead.
 */
export async function startWorkbook(
  context: Context,
  me: Me,
  input: {
    id: string;
    workspaceId: string;
    size: number;
    originalSize: number | null;
  }
) {
  await requireMember(context, me.id, input.workspaceId, 'editor');
  if (!(await isOwnId(input.id, me.id))) throw notFound();
  const [made] = await context.db
    .select({ name: workbook.name, workspaceId: workbook.workspaceId })
    .from(workbook)
    .where(eq(workbook.id, input.id));
  if (made) {
    if (made.workspaceId !== input.workspaceId) throw notFound();
    return { made: { name: made.name } };
  }
  const target = { workspaceId: input.workspaceId, workbookId: null };
  const [doc, original] = await Promise.all([
    startUpload(context, me, { ...target, size: input.size }),
    input.originalSize === null
      ? null
      : startUpload(context, me, { ...target, size: input.originalSize })
  ]);
  return { made: null, doc, original };
}

export async function finishWorkbook(
  context: Context,
  me: Me,
  input: {
    id: string;
    workspaceId: string;
    folderId: string | null;
    name: string;
    docUpload: string;
    originalUpload: string | null;
    stamps: NewStamp[];
  }
) {
  await requireMember(context, me.id, input.workspaceId, 'editor');
  const { id } = input;
  if (
    !(await isOwnId(id, me.id)) ||
    // Their IDs start with the workbook's, so they can't be somebody else's.
    input.stamps.some((s) => !s.id.startsWith(`${id}-`))
  )
    throw notFound();
  const [inFolder] = input.folderId
    ? await context.db
        .select({ id: folder.id })
        .from(folder)
        .where(
          and(
            eq(folder.id, input.folderId),
            eq(folder.workspaceId, input.workspaceId)
          )
        )
    : [];
  const target = { workspaceId: input.workspaceId, workbookId: null };
  const arrived: string[] = [];
  const finish = async (upload: string) => {
    const file = await finishUpload(context, me, { ...target, id: upload });
    arrived.push(file.key);
    return file;
  };
  try {
    const both = await Promise.allSettled([
      finish(input.docUpload),
      input.originalUpload ? finish(input.originalUpload) : null
    ]);
    const [doc, original] = both.map((result) => {
      if (result.status === 'rejected') throw result.reason;
      return result.value;
    }) as [{ key: string; size: number }, { key: string } | null];
    await insertWorkbook(
      context,
      me,
      {
        ...input,
        // The folder may be gone since the upload started.
        folderId: inFolder?.id ?? null,
        key: doc.key,
        originalKey: original?.key ?? null,
        size: doc.size
      },
      input.stamps.map((s) =>
        context.db.insert(stamp).values({
          ...s,
          workbookId: id,
          approverId: null,
          requestedAt: new Date(s.requestedAt),
          stampedAt: s.stampedAt === null ? null : new Date(s.stampedAt)
        })
      )
    );
  } catch (error) {
    // The next try sends them again.
    await dropUnused(context, arrived);
    throw error;
  }
  return { id };
}

async function insertWorkbook(
  context: Context,
  me: Me,
  input: {
    id?: string;
    workspaceId: string;
    folderId: string | null;
    name: string;
    key: string;
    originalKey: string | null;
    size: number;
  },
  more: unknown[] = []
): Promise<string> {
  const id = input.id ?? newId();
  const now = new Date(context.now());
  await context.db.batch([
    context.db.insert(workbook).values({
      id,
      workspaceId: input.workspaceId,
      folderId: input.folderId,
      name: input.name,
      ownerId: me.id,
      key: input.key,
      originalKey: input.originalKey,
      size: input.size,
      revision: 1,
      createdAt: now,
      updatedAt: now,
      updatedBy: me.name
    }),
    context.db.insert(version).values({
      id: newId(),
      workbookId: id,
      key: input.key,
      size: input.size,
      revision: 1,
      hour: Math.floor(now.getTime() / HOUR),
      savedBy: me.name,
      createdAt: now
    }),
    ...(more as [])
  ]);
  return id;
}

export async function copyWorkbook(
  context: Context,
  me: Me,
  input: { id: string }
) {
  const { workbook: from } = await requireWorkbook(
    context,
    me.id,
    input.id,
    'editor'
  );
  const id = await insertWorkbook(context, me, {
    ...from,
    id: undefined,
    name: `${from.name.slice(0, 110)} (copy)`
  });
  await copyStamps(context, from.id, id);
  return { id };
}

async function copyStamps(context: Context, from: string, to: string) {
  const stamps = await context.db
    .select()
    .from(stamp)
    .where(eq(stamp.workbookId, from));
  for (const s of stamps)
    await context.db
      .insert(stamp)
      .values({ ...s, id: newId(), workbookId: to });
}

// Reading ----------------------------------------------------------------

const penOf = (
  book: typeof workbook.$inferSelect,
  me: Me,
  now: number,
  token: string | null
) => {
  const held = !!book.penUserId && !!book.penUntil && book.penUntil.getTime() > now;
  return {
    holder: !held
      ? null
      : book.penUserId === me.id
        ? token !== null && book.penToken === token
          ? ('me' as const)
          : book.penToken === null
            ? ('given' as const)
            : ('me-elsewhere' as const)
        : ('other' as const),
    name: held ? (book.penName ?? '') : '',
    until: held ? book.penUntil!.getTime() : null,
    ask:
      book.askUserId && book.askAt && now - book.askAt.getTime() < 5 * 60_000
        ? {
            name: book.askName ?? '',
            mine: book.askUserId === me.id,
            kept: !!book.askKept
          }
        : null
  };
};

const stampsOf = async (context: Context, workbookId: string) =>
  (
    await context.db
      .select()
      .from(stamp)
      .where(eq(stamp.workbookId, workbookId))
      .orderBy(asc(stamp.requestedAt), asc(stamp.id))
  ).map(({ requestedAt, stampedAt, ...s }) => ({
    ...s,
    workbookId: undefined,
    requestedAt: requestedAt.getTime(),
    stampedAt: stampedAt?.getTime() ?? null
  }));

/** What the editor asks for every 5 seconds. */
export async function readWorkbook(
  context: Context,
  me: Me,
  input: { id: string; penToken: string | null }
) {
  const found = await requireWorkbook(context, me.id, input.id);
  const { workbook: book, role, canApprove } = found;
  return {
    id: book.id,
    workspaceId: book.workspaceId,
    name: book.name,
    folderId: book.folderId,
    role,
    canApprove: canApprove && role !== 'viewer',
    revision: book.revision,
    hasOriginal: book.originalKey !== null,
    updatedAt: book.updatedAt.getTime(),
    updatedBy: book.updatedBy,
    pen: penOf(book, me, context.now(), input.penToken),
    stamps: config.features.stamps ? await stampsOf(context, book.id) : []
  };
}

/** The Storage key of a part, for the route that streams it. */
export async function contentKey(
  context: Context,
  userId: string,
  input: { id: string; part: 'doc' | 'original'; versionId: string | null }
): Promise<{ key: string; revision: number }> {
  const { workbook: book } = await requireWorkbook(context, userId, input.id);
  if (input.part === 'original') {
    if (!book.originalKey) throw notFound();
    return { key: book.originalKey, revision: book.revision };
  }
  if (!input.versionId) return { key: book.key, revision: book.revision };
  const [found] = await context.db
    .select({ key: version.key, revision: version.revision })
    .from(version)
    .where(and(eq(version.id, input.versionId), eq(version.workbookId, book.id)));
  if (!found) throw notFound();
  return found;
}

// Saving and the pen -----------------------------------------------------

const penEnd = (now: number) => new Date(now + config.pen.holdSeconds * 1000);
const noAsk = { askUserId: null, askName: null, askAt: null, askKept: null };

/**
 * Takes the pen when it's free, or when its holder gave it to this person.
 * The database decides, so of 2 people at once 1 gets it.
 */
export async function takePen(
  context: Context,
  me: Me,
  input: { id: string; penToken: string | null }
): Promise<{ token: string | null }> {
  await requireWorkbook(context, me.id, input.id, 'editor');
  const now = context.now();
  const token = input.penToken ?? newToken();
  const [mine] = await context.db
    .update(workbook)
    .set({
      penUserId: me.id,
      penName: me.name,
      penToken: token,
      penUntil: penEnd(now),
      askUserId: sql`case when ${workbook.askUserId} = ${me.id} then null else ${workbook.askUserId} end`
    })
    .where(
      and(
        eq(workbook.id, input.id),
        sql`(${workbook.penUserId} is null or ${workbook.penUntil} <= ${now} or ${workbook.penToken} = ${token} or (${workbook.penUserId} = ${me.id} and ${workbook.penToken} is null))`
      )
    )
    .returning({ token: workbook.penToken });
  return { token: mine?.token ?? null };
}

export async function askForPen(
  context: Context,
  me: Me,
  input: { id: string }
) {
  await requireWorkbook(context, me.id, input.id, 'editor');
  await context.db
    .update(workbook)
    .set({
      askUserId: me.id,
      askName: me.name,
      askAt: new Date(context.now()),
      askKept: false
    })
    .where(eq(workbook.id, input.id));
}

/** The holder gives the pen to whoever asked, or keeps it for now. */
export async function answerAsk(
  context: Context,
  me: Me,
  input: { id: string; penToken: string; give: boolean }
) {
  const { workbook: book } = await requireWorkbook(
    context,
    me.id,
    input.id,
    'editor'
  );
  const holder = and(
    eq(workbook.id, input.id),
    eq(workbook.penUserId, me.id),
    eq(workbook.penToken, input.penToken)
  );
  if (!input.give) {
    await context.db.update(workbook).set({ askKept: true }).where(holder);
    return;
  }
  await context.db
    .update(workbook)
    .set(
      book.askUserId
        ? {
            // Kept for them until their page picks it up.
            penUserId: book.askUserId,
            penName: book.askName,
            penToken: null,
            penUntil: penEnd(context.now()),
            ...noAsk
          }
        : { penUserId: null, penName: null, penToken: null, penUntil: null }
    )
    .where(holder);
}

export async function startSave(
  context: Context,
  me: Me,
  input: { id: string; size: number }
) {
  const { workbook: book } = await requireWorkbook(
    context,
    me.id,
    input.id,
    'editor'
  );
  return startUpload(context, me, {
    workspaceId: book.workspaceId,
    workbookId: book.id,
    size: input.size
  });
}

export type SaveInput = {
  id: string;
  upload: string;
  penToken: string | null;
  /** The revision these changes were made on */
  revision: number;
  /** Where stamps are now; rows and columns may have moved them */
  places: { id: string; sheetId: string; range: Range }[];
  /** Requests whose cells were removed */
  removedStamps: string[];
  /** A name makes this save a named version too */
  versionName: string | null;
};

/**
 * Saves only with the pen and only on top of the newest revision. Anything
 * else becomes a copy beside the workbook, so that no work is lost and
 * nothing newer is replaced.
 */
export async function finishSave(context: Context, me: Me, input: SaveInput) {
  const { workbook: book } = await requireWorkbook(
    context,
    me.id,
    input.id,
    'editor'
  );
  const file = await finishUpload(context, me, {
    id: input.upload,
    workspaceId: book.workspaceId,
    workbookId: book.id
  });
  const now = context.now();
  const [saved] = input.penToken
    ? await context.db
        .update(workbook)
        .set({
          key: file.key,
          size: file.size,
          revision: sql`${workbook.revision} + 1`,
          updatedAt: new Date(now),
          updatedBy: me.name,
          penUntil: penEnd(now)
        })
        .where(
          and(
            eq(workbook.id, input.id),
            eq(workbook.revision, input.revision),
            eq(workbook.penUserId, me.id),
            // A pen that ran out still counts until somebody else takes it.
            eq(workbook.penToken, input.penToken)
          )
        )
        .returning({ revision: workbook.revision })
    : [];
  if (!saved) {
    const day = new Intl.DateTimeFormat('en-US', {
      month: 'short',
      day: 'numeric',
      timeZone: 'UTC'
    }).format(now);
    const copy = `${book.name.slice(0, 70)} (${me.name.slice(0, 30)}’s copy, ${day})`;
    const id = await insertWorkbook(context, me, {
      workspaceId: book.workspaceId,
      folderId: book.folderId,
      name: copy,
      key: file.key,
      originalKey: book.originalKey,
      size: file.size
    });
    await copyStamps(context, book.id, id);
    return { saved: false as const, copyId: id, copyName: copy };
  }
  await keepVersion(context, me, {
    workbookId: book.id,
    key: file.key,
    size: file.size,
    revision: saved.revision,
    name: input.versionName
  });
  for (const place of input.places)
    await context.db
      .update(stamp)
      .set({ sheetId: place.sheetId, range: place.range })
      .where(and(eq(stamp.id, place.id), eq(stamp.workbookId, book.id)));
  for (const gone of input.removedStamps)
    await context.db
      .delete(stamp)
      .where(and(eq(stamp.id, gone), eq(stamp.workbookId, book.id)));
  await dropUnused(context, [book.key]);
  return { saved: true as const, revision: saved.revision };
}

// Versions ---------------------------------------------------------------

/** 1 version for each hour of work, 1 for each name, and 50 at most. */
async function keepVersion(
  context: Context,
  me: Me,
  input: {
    workbookId: string;
    key: string;
    size: number;
    revision: number;
    name: string | null;
  }
) {
  const { db } = context;
  const now = context.now();
  const values = {
    workbookId: input.workbookId,
    key: input.key,
    size: input.size,
    revision: input.revision,
    savedBy: me.name,
    createdAt: new Date(now)
  };
  const hour = Math.floor(now / HOUR);
  await db
    .insert(version)
    .values({ ...values, id: newId(), hour })
    .onConflictDoUpdate({
      target: [version.workbookId, version.hour],
      set: values
    });
  if (input.name)
    await db
      .insert(version)
      .values({ ...values, id: newId(), hour: null, name: input.name });
  const extra = await db
    .select({ id: version.id, key: version.key })
    .from(version)
    .where(eq(version.workbookId, input.workbookId))
    // Newest first; among the rest, named versions are kept longest.
    .orderBy(
      desc(sql`${version.revision} = ${input.revision}`),
      desc(sql`${version.name} is not null`),
      desc(version.createdAt)
    )
    .limit(100)
    .offset(config.versions.keep);
  if (!extra.length) return;
  await db.delete(version).where(
    inArray(
      version.id,
      extra.map((e) => e.id)
    )
  );
  await dropUnused(
    context,
    extra.map((e) => e.key)
  );
}

export async function listVersions(
  context: Context,
  me: Me,
  input: { id: string }
) {
  const { workbook: book, role } = await requireWorkbook(
    context,
    me.id,
    input.id
  );
  const versions = await context.db
    .select({
      id: version.id,
      name: version.name,
      revision: version.revision,
      savedBy: version.savedBy,
      size: version.size,
      createdAt: version.createdAt
    })
    .from(version)
    .where(eq(version.workbookId, input.id))
    .orderBy(desc(version.createdAt), desc(sql`${version.name} is null`));
  return {
    name: book.name,
    revision: book.revision,
    hasOriginal: book.originalKey !== null,
    role,
    versions
  };
}

/** Gives the workbook as it's saved now a name of its own. */
export async function nameVersion(
  context: Context,
  me: Me,
  input: { id: string; name: string }
) {
  const { workbook: book } = await requireWorkbook(
    context,
    me.id,
    input.id,
    'editor'
  );
  await keepVersion(context, me, {
    workbookId: book.id,
    key: book.key,
    size: book.size,
    revision: book.revision,
    name: input.name
  });
}

/** Puts an earlier version on top, as a new revision. */
export async function restoreVersion(
  context: Context,
  me: Me,
  input: { id: string; versionId: string }
) {
  const { workbook: book } = await requireWorkbook(
    context,
    me.id,
    input.id,
    'editor'
  );
  const [from] = await context.db
    .select()
    .from(version)
    .where(
      and(eq(version.id, input.versionId), eq(version.workbookId, input.id))
    );
  if (!from) throw notFound();
  const now = context.now();
  // What's there now stays available under its own name.
  const [done] = await context.db
    .update(workbook)
    .set({
      key: from.key,
      size: from.size,
      revision: sql`${workbook.revision} + 1`,
      updatedAt: new Date(now),
      updatedBy: me.name
    })
    .where(
      and(
        eq(workbook.id, input.id),
        eq(workbook.revision, book.revision),
        sql`(${workbook.penUserId} is null or ${workbook.penUserId} = ${me.id} or ${workbook.penUntil} <= ${now})`
      )
    )
    .returning({ revision: workbook.revision });
  if (!done)
    throw new Refusal(
      `${book.penName ?? 'Somebody'} is editing this workbook. Ask for the pen before you restore a version.`
    );
  await context.db.insert(version).values({
    id: newId(),
    workbookId: book.id,
    key: book.key,
    size: book.size,
    revision: book.revision,
    hour: null,
    name: 'Before restoring',
    savedBy: book.updatedBy,
    createdAt: book.updatedAt
  });
  await keepVersion(context, me, {
    workbookId: book.id,
    key: from.key,
    size: from.size,
    revision: done.revision,
    name: null
  });
  return { revision: done.revision };
}

// Links ------------------------------------------------------------------

export async function readLink(
  context: Context,
  me: Me,
  input: { id: string }
) {
  await requireWorkbook(context, me.id, input.id, 'editor');
  const [found] = await context.db
    .select({
      token: link.token,
      canDownload: link.canDownload,
      createdBy: link.createdBy,
      createdAt: link.createdAt
    })
    .from(link)
    .where(eq(link.workbookId, input.id));
  return found ?? null;
}

/** Turns the link on, or replaces it so that the earlier one stops working. */
export async function makeLink(
  context: Context,
  me: Me,
  input: { id: string; canDownload: boolean }
) {
  if (!config.features.shareLinks) throw notFound();
  await requireWorkbook(context, me.id, input.id, 'editor');
  const values = {
    token: newToken(),
    canDownload: input.canDownload,
    createdBy: me.name,
    createdAt: new Date(context.now())
  };
  await context.db
    .insert(link)
    .values({ workbookId: input.id, ...values })
    .onConflictDoUpdate({ target: link.workbookId, set: values });
  return { token: values.token };
}

export async function setLinkDownload(
  context: Context,
  me: Me,
  input: { id: string; canDownload: boolean }
) {
  await requireWorkbook(context, me.id, input.id, 'editor');
  await context.db
    .update(link)
    .set({ canDownload: input.canDownload })
    .where(eq(link.workbookId, input.id));
}

export async function removeLink(
  context: Context,
  me: Me,
  input: { id: string }
) {
  await requireWorkbook(context, me.id, input.id, 'editor');
  await context.db.delete(link).where(eq(link.workbookId, input.id));
}

/** What a visitor with the link sees; nothing about the workspace. */
export async function readShared(context: Context, token: string) {
  const { workbook: book, canDownload } = await requireLink(context, token);
  return {
    name: book.name,
    canDownload,
    hasOriginal: canDownload && book.originalKey !== null,
    updatedAt: book.updatedAt.getTime(),
    revision: book.revision,
    stamps: config.features.stamps ? await stampsOf(context, book.id) : []
  };
}

export async function sharedKey(
  context: Context,
  token: string,
  part: 'doc' | 'original'
): Promise<{ key: string; revision: number }> {
  const { workbook: book, canDownload } = await requireLink(context, token);
  if (part === 'doc') return { key: book.key, revision: book.revision };
  if (!canDownload || !book.originalKey) throw notFound();
  return { key: book.originalKey, revision: book.revision };
}
