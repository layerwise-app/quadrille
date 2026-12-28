import { useQuery, useQueryClient } from '@tanstack/react-query';
import { createFileRoute, Link, useNavigate } from '@tanstack/react-router';
import { useCallback, useMemo, useState } from 'react';
import { toast } from 'sonner';
import { Logo } from '~/components/logo';
import { MissingWorkbook } from '~/components/sheet-states';
import { SureDialog } from '~/components/small-dialogs';
import { Button } from '~/components/ui/button';
import { SheetView } from '~/editor/sheet-view';
import type { EditorSession } from '~/editor/session';
import { memberUrl, readContents } from '~/files/remote';
import { count, dateTime } from '~/lib/format';
import { config } from '~/quadrille.config';
import { listVersions, restoreVersion } from '~/server/functions';
import { seo } from '~/utils/seo';
import { compareVersions } from '~/workbook/compare-versions';

export const Route = createFileRoute('/dashboard/w/$id/versions')({
  ssr: false,
  validateSearch: (s): { v?: string } =>
    typeof s.v === 'string' ? { v: s.v } : {},
  head: () => seo({ title: `Versions — ${config.name}`, noindex: true }),
  component: VersionsPage
});

/** Look at any version, see what changed since, and restore it. */
function VersionsPage() {
  const { id } = Route.useParams();
  const { v } = Route.useSearch();
  const navigate = useNavigate({ from: '/dashboard/w/$id/versions' });
  const queries = useQueryClient();
  const [session, setSession] = useState<EditorSession | null>(null);
  const [comparing, setComparing] = useState(true);
  const [restoring, setRestoring] = useState(false);
  const list = useQuery({
    queryKey: ['versions', id],
    queryFn: () => listVersions({ data: { id } }),
    staleTime: 0
  });
  const versions = list.data?.versions ?? [];
  const chosen = versions.find((x) => x.id === v) ?? versions[0];
  const newest = versions.find(
    (x) => x.revision === list.data?.revision && x.name === null
  ) ?? versions[0];

  const read = (version: string | undefined) => ({
    queryKey: ['version', id, version],
    queryFn: () => readContents(memberUrl(id, version), false),
    enabled: !!version,
    staleTime: Infinity,
    gcTime: 60_000
  });
  const shown = useQuery(read(chosen?.id));
  const latest = useQuery(read(newest?.id));
  const isNewest = chosen?.revision === list.data?.revision;
  const difference = useMemo(
    () =>
      shown.data && latest.data && !isNewest
        ? compareVersions(shown.data.doc, latest.data.doc)
        : null,
    [shown.data, latest.data, isNewest]
  );
  // The view changes its workbook, so it gets its own copy.
  const copy = useMemo(
    () =>
      shown.data && { doc: structuredClone(shown.data.doc), original: null },
    [shown.data]
  );
  const onReady = useCallback((s: EditorSession | null) => setSession(s), []);

  if (list.isError)
    return (
      <MissingWorkbook
        title='These versions aren’t here'
        message='The workbook may be in Trash, or you don’t have access to it.'
        action='Go to your workbooks'
        onHome={() => void navigate({ to: '/dashboard' })}
      />
    );

  return (
    <div className='flex h-dvh flex-col overflow-hidden'>
      <header className='flex h-11 shrink-0 items-center border-b border-line-strong'>
        <Link
          to='/dashboard'
          aria-label='All workbooks'
          className='flex h-full w-[46px] shrink-0 items-center justify-center hover:bg-wash focus-visible:outline-offset-[-2px]'
        >
          <Logo className='size-6' />
        </Link>
        <span className='h-full w-[1.5px] shrink-0 bg-margin' />
        <h1 className='min-w-0 flex-1 truncate px-3 text-sm font-semibold'>
          {list.data?.name ?? 'Workbook'}
          <span className='font-normal text-soft'> versions</span>
        </h1>
        <Button asChild variant='outline' size='sm' className='mr-2'>
          <Link to='/dashboard/w/$id' params={{ id }}>
            Back to the workbook
          </Link>
        </Button>
      </header>
      <div className='flex min-h-0 flex-1 max-md:flex-col'>
        <nav
          aria-label='Versions'
          className='shrink-0 overflow-y-auto border-margin text-[13px] max-md:max-h-44 max-md:border-b-2 md:w-64 md:border-r-[1.5px]'
        >
          {list.isPending ? (
            <p role='status' className='px-4 py-3 text-soft'>
              Loading versions
            </p>
          ) : null}
          <ul>
            {versions.map((x) => (
              <li key={x.id} className='border-b'>
                <button
                  type='button'
                  aria-current={x.id === chosen?.id ? 'true' : undefined}
                  onClick={() =>
                    void navigate({ search: { v: x.id }, replace: true })
                  }
                  className='w-full cursor-pointer px-4 py-2 text-left hover:bg-wash focus-visible:outline-offset-[-2px] aria-[current=true]:bg-wash'
                >
                  <span className='block truncate font-medium'>
                    {x.name ?? dateTime(new Date(x.createdAt))}
                  </span>
                  <span className='block truncate text-soft'>
                    {x.name
                      ? `${dateTime(new Date(x.createdAt))}, ${x.savedBy}`
                      : x.id === newest?.id
                        ? `Newest, saved by ${x.savedBy}`
                        : `Saved by ${x.savedBy}`}
                  </span>
                </button>
              </li>
            ))}
          </ul>
        </nav>
        <div className='flex min-h-0 min-w-0 flex-1 flex-col'>
          <div className='flex min-h-11 shrink-0 flex-wrap items-center gap-2 border-b px-3 py-1.5 text-[13px]'>
            <p className='min-w-0 flex-1'>
              {isNewest
                ? 'This is what the workbook says now.'
                : difference
                  ? difference.changes.length
                    ? `${difference.more ? 'More than ' : ''}${count(difference.changes.length, 'cell')} changed since this version.`
                    : 'The cells are the same as now.'
                  : 'Comparing with now.'}
            </p>
            {!isNewest ? (
              <Button
                variant='outline'
                size='sm'
                aria-pressed={comparing}
                onClick={() => setComparing((now) => !now)}
                className='aria-pressed:bg-wash max-md:hidden'
              >
                Compare
              </Button>
            ) : null}
            {!isNewest && list.data && list.data.role !== 'viewer' ? (
              <Button size='sm' onClick={() => setRestoring(true)}>
                Restore this version
              </Button>
            ) : null}
          </div>
          <div className='flex min-h-0 flex-1'>
            <div className='relative min-w-0 flex-1'>
              {copy ? (
                <SheetView key={chosen?.id} workbook={copy} onReady={onReady} />
              ) : (
                <p role='status' className='px-4 py-3 text-[13px] text-soft'>
                  {shown.isError
                    ? 'This version didn’t load. Reload the page to try again.'
                    : 'Loading the version'}
                </p>
              )}
            </div>
            {comparing && difference?.changes.length ? (
              <section
                aria-label='Changes since this version'
                className='w-[300px] shrink-0 overflow-y-auto border-l border-line-strong bg-popover text-[13px] max-md:hidden'
              >
                <div className='grid grid-cols-[4.5rem_1fr] border-b py-1.5 text-xs text-soft'>
                  <span className='pl-4'>Cell</span>
                  <span className='pl-2.5'>Then, and now</span>
                </div>
                {difference.changes.slice(0, 500).map((c, i) => (
                  <button
                    key={i}
                    type='button'
                    onClick={() => session?.goTo(c.sheetId, c)}
                    className='grid w-full cursor-pointer grid-cols-[4.5rem_1fr] border-b text-left hover:bg-wash focus-visible:outline-offset-[-2px]'
                  >
                    <span className='min-w-0 truncate py-1.5 pl-4'>
                      {c.ref || 'Sheet'}
                      <span className='block truncate text-xs text-soft'>
                        {c.sheetName}
                      </span>
                    </span>
                    <span className='min-w-0 border-l-[1.5px] border-l-margin py-1.5 pr-3 pl-2.5'>
                      <span className='block truncate text-soft' title={c.before}>
                        {c.before || '(empty)'}
                      </span>
                      <span className='block truncate font-medium' title={c.after}>
                        {c.after || '(empty)'}
                      </span>
                    </span>
                  </button>
                ))}
                {difference.changes.length > 500 ? (
                  <p className='px-4 py-3 text-soft'>
                    And {(difference.changes.length - 500).toLocaleString('en-US')}{' '}
                    more.
                  </p>
                ) : null}
              </section>
            ) : null}
          </div>
        </div>
      </div>
      {restoring && chosen ? (
        <SureDialog
          title='Restore this version?'
          message={`The workbook goes back to ${chosen.name ? `“${chosen.name}”` : dateTime(new Date(chosen.createdAt))}. What it says now stays in this list as “Before restoring”.`}
          action='Restore'
          onClose={() => setRestoring(false)}
          onSure={async () => {
            try {
              await restoreVersion({ data: { id, versionId: chosen.id } });
              await queries.invalidateQueries({ queryKey: ['versions', id] });
              toast('The version is restored.');
              await navigate({ search: {}, replace: true });
            } catch (error) {
              toast(error instanceof Error ? error.message : 'That didn’t work.');
            }
          }}
        />
      ) : null}
    </div>
  );
}
