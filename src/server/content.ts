import type { Context } from './context';
import { Refusal } from './context';

/**
 * Streams workbook contents after access was checked. Everything that isn't
 * allowed gets the same empty 404.
 */
export async function contentResponse(
  context: Context,
  find: () => Promise<{ key: string; revision: number }>
): Promise<Response> {
  const headers = {
    'cache-control': 'private, no-store',
    'x-content-type-options': 'nosniff',
    'x-robots-tag': 'noindex',
    'referrer-policy': 'no-referrer'
  };
  try {
    const { key, revision } = await find();
    const object = await context.storage.get(key);
    if (!object) return new Response(null, { status: 404, headers });
    return new Response(object.body, {
      headers: {
        ...headers,
        'content-type': 'application/octet-stream',
        'content-disposition': 'attachment',
        'x-revision': String(revision)
      }
    });
  } catch (error) {
    if (error instanceof Refusal)
      return new Response(null, { status: 404, headers });
    throw error;
  }
}

export const partOf = (url: URL) =>
  url.searchParams.get('part') === 'original' ? 'original' : 'doc';
