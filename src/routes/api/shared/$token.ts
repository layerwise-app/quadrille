import { createFileRoute } from '@tanstack/react-router';
import { contentResponse, partOf } from '~/server/content';
import { serverContext } from '~/server/functions';
import { sharedKey } from '~/server/workbooks';

/** A workbook's contents for anybody with its link, while the link is on. */
export const Route = createFileRoute('/api/shared/$token')({
  server: {
    handlers: {
      GET: ({ request, params }) => {
        const context = serverContext();
        const part = partOf(new URL(request.url));
        return contentResponse(context, () =>
          sharedKey(context, params.token, part)
        );
      }
    }
  }
});
