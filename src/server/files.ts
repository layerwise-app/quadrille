import { and, eq, inArray, lt, or } from 'drizzle-orm';
import { upload, version, workbook } from '~/db/schema';
import { getStorageErrorCode } from '~/lib/storage';
import { newId } from '~/lib/ids';
import { config } from '~/quadrille.config';
import { notFound, Refusal, type Context, type Me } from './context';

const folderOf = (workspaceId: string) => `workspaces/${workspaceId}/`;
const HOUR = 3_600_000;

function explain(error: unknown): unknown {
  switch (getStorageErrorCode(error)) {
    case 'StorageQuotaExceeded':
      return new Refusal(
        'The workspace’s storage is full. Delete workbooks from Trash and try again.'
      );
    case 'FileTooLarge':
      return new Refusal(
        'This workbook is too large to save here. Download it to keep your changes.'
      );
    case 'UploadNotFound':
    case 'UploadIncomplete':
      return new Refusal('The upload didn’t finish. Try again.');
    default:
      return error;
  }
}

/** Lets the browser send 1 file straight to storage. */
export async function startUpload(
  context: Context,
  me: Me,
  target: { workspaceId: string; workbookId: string | null; size: number }
) {
  if (target.size < 1 || target.size > config.limits.maxStoredBytes)
    throw new Refusal(
      'This workbook is too large to save here. Download it to keep your changes.'
    );
  const key = `${folderOf(target.workspaceId)}${newId(24)}`;
  try {
    const made = await context.storage.createUpload({
      key,
      size: target.size,
      contentType: 'application/octet-stream'
    });
    await context.db.insert(upload).values({
      id: made.id,
      userId: me.id,
      workspaceId: target.workspaceId,
      workbookId: target.workbookId,
      key,
      size: target.size,
      createdAt: new Date(context.now())
    });
    return { id: made.id, url: made.url, headers: made.headers };
  } catch (error) {
    throw explain(error);
  }
}

/** Takes in a finished upload, once, from the person who started it. */
export async function finishUpload(
  context: Context,
  me: Me,
  target: { id: string; workspaceId: string; workbookId: string | null }
): Promise<{ key: string; size: number }> {
  const [found] = await context.db
    .delete(upload)
    .where(and(eq(upload.id, target.id), eq(upload.userId, me.id)))
    .returning();
  if (
    !found ||
    found.workspaceId !== target.workspaceId ||
    found.workbookId !== target.workbookId
  )
    throw notFound();
  try {
    await context.storage.completeUpload(found.id);
  } catch (error) {
    // The first try may have worked and only its answer got lost.
    if (
      getStorageErrorCode(error) !== 'UploadNotFound' ||
      !(await isStored(context, found.key, found.size))
    )
      throw explain(error);
  }
  return { key: found.key, size: found.size };
}

async function isStored(context: Context, key: string, size: number) {
  const { objects } = await context.storage.list({ prefix: key, limit: 1 });
  return objects[0]?.key === key && objects[0].size === size;
}

/** Deletes files that no workbook and no version needs any more. */
export async function dropUnused(
  context: Context,
  keys: (string | null)[]
): Promise<void> {
  const candidates = [...new Set(keys.filter((k): k is string => !!k))];
  // SQLite on Cloudflare takes at most 100 values in a statement.
  for (let i = 0; i < candidates.length; i += 40) {
    const some = candidates.slice(i, i + 40);
    const [books, versions] = await Promise.all([
      context.db
        .select({ key: workbook.key, original: workbook.originalKey })
        .from(workbook)
        .where(
          or(inArray(workbook.key, some), inArray(workbook.originalKey, some))
        ),
      context.db
        .select({ key: version.key })
        .from(version)
        .where(inArray(version.key, some))
    ]);
    const used = new Set([
      ...books.flatMap((b) => [b.key, b.original]),
      ...versions.map((v) => v.key)
    ]);
    const unused = some.filter((key) => !used.has(key));
    if (!unused.length) continue;
    // A leftover file costs a little space; failing here would cost work.
    await context.storage.delete(unused).catch((error: unknown) => {
      console.warn('[storage] files were left behind', error);
    });
  }
}

/** Removes uploads that were never finished, and files that did arrive. */
export async function dropOldUploads(
  context: Context,
  workspaceId: string
): Promise<void> {
  const old = await context.db
    .delete(upload)
    .where(
      and(
        eq(upload.workspaceId, workspaceId),
        lt(upload.createdAt, new Date(context.now() - 24 * HOUR))
      )
    )
    .returning({ key: upload.key });
  await dropUnused(
    context,
    old.map((u) => u.key)
  );
}

export async function deleteWorkspaceFiles(
  context: Context,
  workspaceId: string
): Promise<void> {
  for (let round = 0; round < 200; round++) {
    const { objects } = await context.storage.list({
      prefix: folderOf(workspaceId),
      limit: 500
    });
    if (!objects.length) return;
    await context.storage.delete(objects.map((o) => o.key));
  }
}
