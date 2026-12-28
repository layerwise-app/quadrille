import { createFileRoute, Outlet } from '@tanstack/react-router';
import { requireSession } from '~/lib/auth-guard';
import { listWorkspaces } from '~/server/functions';

/** Signed-in pages. `ws` says which workspace they show. */
export const Route = createFileRoute('/dashboard')({
  validateSearch: (search): { ws?: string } =>
    typeof search.ws === 'string' && /^[\w-]{1,80}$/.test(search.ws)
      ? { ws: search.ws }
      : {},
  beforeLoad: async ({ location, search }) => {
    const user = await requireSession(location.pathname);
    const workspaces = await listWorkspaces();
    return {
      user,
      workspaces,
      workspace: workspaces.find((w) => w.id === search.ws) ?? workspaces[0]!
    };
  },
  staleTime: 30_000,
  component: Outlet
});
