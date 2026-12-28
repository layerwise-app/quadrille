import { createFileRoute } from '@tanstack/react-router';
import { notFound } from '~/server/context';
import { contentResponse, partOf } from '~/server/content';
import { currentUser, serverContext } from '~/server/functions';
import { contentKey } from '~/server/workbooks';

/** A saved workbook's contents, for members of its workspace. */
export const Route = createFileRoute('/api/workbooks/$id')({
  server: {
    handlers: {
      GET: ({ request, params }) => {
        const context = serverContext();
        const url = new URL(request.url);
        return contentResponse(context, async () => {
          const me = await currentUser();
          if (!me) throw notFound();
          return contentKey(context, me.id, {
            id: params.id,
            part: partOf(url),
            versionId: url.searchParams.get('version')
          });
        });
      }
    }
  }
});
