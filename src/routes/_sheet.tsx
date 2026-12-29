import { createFileRoute, Outlet } from '@tanstack/react-router';
import { GuestSheet, type Who } from '~/components/guest-sheet';
import { getAuthSession } from '~/lib/auth.functions';
import { config } from '~/quadrille.config';

/**
 * The spreadsheet without an account. It belongs to the route above / and
 * /sheet/…, so an empty workbook gets its own address without starting again.
 */
export const Route = createFileRoute('/_sheet')({
  loader: async (): Promise<Who> => {
    if (!config.features.accounts) return 'guest';
    try {
      return (await getAuthSession()) ? 'member' : 'guest';
    } catch {
      // Without a connection the sheet still works.
      return 'unknown';
    }
  },
  staleTime: Infinity,
  component: () => (
    <>
      <GuestSheet who={Route.useLoaderData()} />
      <Outlet />
    </>
  )
});
