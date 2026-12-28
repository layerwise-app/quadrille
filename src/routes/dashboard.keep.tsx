import { createFileRoute, Link } from '@tanstack/react-router';
import { useEffect, useRef, useState } from 'react';
import { AppFrame } from '~/components/app-frame';
import { ConfirmEmail } from '~/components/confirm-email';
import { Button } from '~/components/ui/button';
import type { ArrivalState } from '~/files/arrivals';
import { listLocal, type LocalSummary } from '~/files/local-store';
import { useArrivals } from '~/files/use-arrivals';
import { dateTime, fileSize } from '~/lib/format';
import { cn } from '~/lib/utils';
import { config } from '~/quadrille.config';
import { seo } from '~/utils/seo';

export const Route = createFileRoute('/dashboard/keep')({
  head: () =>
    seo({ title: `Workbooks in this browser — ${config.name}`, noindex: true }),
  component: KeepPage
});

type Progress =
  /** On its way, under the ID it has in the workspace */
  | { is: 'sent'; id: string }
  | { is: 'failed'; message: string };

/** After signing up: each workbook is uploaded only when it's asked for. */
function KeepPage() {
  const { user, workspace, workspaces } = Route.useRouteContext();
  const [list, setList] = useState<LocalSummary[] | null>(null);
  const [progress, setProgress] = useState<Record<string, Progress>>({});

  useEffect(() => {
    listLocal().then(setList, () => setList([]));
  }, []);

  const arrivals = useArrivals(user.id);

  const starting = useRef(new Set<string>());
  const upload = async (id: string) => {
    if (starting.current.has(id)) return;
    starting.current.add(id);
    const set = (next: Progress) => setProgress((p) => ({ ...p, [id]: next }));
    try {
      const { arriveFromLocal } = await import('~/files/arrivals');
      const target = { userId: user.id, workspaceId: workspace.id };
      set({ is: 'sent', id: await arriveFromLocal(id, target) });
    } catch (error) {
      set({
        is: 'failed',
        message: `${error instanceof Error ? error.message : 'The upload didn’t work.'} It’s still in this browser.`
      });
    }
    starting.current.delete(id);
  };
  /** What the line under the name says, and whether it's bad news */
  const told = (book: LocalSummary): [string, boolean] => {
    const now = progress[book.id];
    if (!now) return [`${fileSize(book.size)}, changed ${dateTime(book.updatedAt)}`, false];
    if (now.is === 'failed') return [now.message, true];
    const state: ArrivalState | undefined = arrivals.find((a) => a.id === now.id);
    if (state?.status === 'done') return [`Moved to ${workspace.name}`, false];
    if (state?.status === 'kept-here')
      return ['It couldn’t go into the workspace, so it’s still only in this browser.', true];
    if (state?.status === 'failed')
      return [`${state.message} It’s kept in this browser and tried again.`, true];
    if (state?.status === 'offline')
      return ['You’re offline. It’s uploaded when the connection is back.', true];
    return ['Uploading. You can open it already.', false];
  };
  const canUpload = workspace.role !== 'viewer';

  return (
    <AppFrame workspace={workspace} workspaces={workspaces} user={user}>
      {!user.emailVerified ? <ConfirmEmail email={user.email} /> : null}
      <div className='border-b px-4 pt-4 pb-4 md:px-6'>
        <h1 className='font-heading text-2xl'>Workbooks in this browser</h1>
        <p className='mt-1 max-w-prose text-sm text-pretty text-soft'>
          These were opened without an account and never left this computer. An
          upload moves a workbook to “{workspace.name}”, where every member can
          see it. The others stay here.
        </p>
      </div>
      {list === null ? (
        <p role='status' className='px-4 py-6 text-sm text-soft md:px-6'>
          Looking in this browser
        </p>
      ) : list.length === 0 ? (
        <p className='px-4 py-6 text-sm text-soft md:px-6'>
          Nothing is left to upload.
        </p>
      ) : (
        <ul className='border-b text-sm'>
          {list.map((book) => {
            const now = progress[book.id];
            const [text, isBad] = told(book);
            const isLocal =
              now?.is === 'sent' &&
              arrivals.some((a) => a.id === now.id && a.status === 'kept-here');
            return (
              <li
                key={book.id}
                className='flex flex-wrap items-center gap-x-4 gap-y-2 border-b px-4 py-2.5 last:border-b-0 md:px-6'
              >
                <div className='min-w-48 flex-1'>
                  <p className='truncate font-medium'>{book.name}</p>
                  <p
                    className={cn('text-[13px]', isBad ? 'text-destructive' : 'text-soft')}
                    role={now ? 'status' : undefined}
                  >
                    {text}
                  </p>
                </div>
                {now?.is === 'sent' ? (
                  <Button asChild variant='outline' size='sm'>
                    <Link
                      to={isLocal ? '/sheet/$id' : '/dashboard/w/$id'}
                      params={{ id: now.id }}
                    >
                      Open
                    </Link>
                  </Button>
                ) : (
                  <>
                    <Button asChild variant='ghost' size='sm'>
                      <Link to='/sheet/$id' params={{ id: book.id }}>
                        Look inside
                      </Link>
                    </Button>
                    {canUpload ? (
                      <Button size='sm' onClick={() => void upload(book.id)}>
                        Upload
                      </Button>
                    ) : null}
                  </>
                )}
              </li>
            );
          })}
        </ul>
      )}
      <div className='px-4 py-5 md:px-6'>
        <Button asChild variant='outline'>
          <Link to='/dashboard' search={{ ws: workspace.id }}>
            Go to the workspace
          </Link>
        </Button>
      </div>
    </AppFrame>
  );
}
