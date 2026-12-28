import { createFileRoute, Outlet } from '@tanstack/react-router';
import { useArrivals } from '~/files/use-arrivals';
import { requireSession } from '~/lib/auth-guard';
import { listWorkspaces } from '~/server/functions';

type Visitor = {
  user: Awaited<ReturnType<typeof requireSession>>;
  workspaces: Awaited<ReturnType<typeof listWorkspaces>>;
};
let last: Visitor | null = null;

/**
 * Who is here and their workspaces. Without a connection, a page that was
 * open goes on with what it knew, so a dropped file still opens. The server
 * checks every request by itself.
 */
async function visitor(path: string): Promise<Visitor> {
  if (import.meta.env.SSR) {
    const user = await requireSession(path);
    return { user, workspaces: await listWorkspaces() };
  }
  if (last && !navigator.onLine) return last;
  try {
    const user = await requireSession(path);
    return (last = { user, workspaces: await listWorkspaces() });
  } catch (error) {
    if (last && error instanceof TypeError) return last;
    throw error;
  }
}

/** Signed-in pages. `ws` says which workspace they show. */
export const Route = createFileRoute('/dashboard')({
  validateSearch: (search): { ws?: string } =>
    typeof search.ws === 'string' && /^[\w-]{1,80}$/.test(search.ws)
      ? { ws: search.ws }
      : {},
  beforeLoad: async ({ location, search }) => {
    const { user, workspaces } = await visitor(location.pathname);
    return {
      user,
      workspaces,
      workspace: workspaces.find((w) => w.id === search.ws) ?? workspaces[0]!
    };
  },
  staleTime: 30_000,
  component: () => {
    // Goes on with uploads from an earlier visit, on every signed-in page.
    useArrivals(Route.useRouteContext().user.id);
    return <Outlet />;
  }
});
