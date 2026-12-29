import { keepPreviousData, useQuery, useQueryClient } from '@tanstack/react-query';
import { createFileRoute, Link, useNavigate } from '@tanstack/react-router';
import {
  ArrowDownIcon,
  ArrowUpIcon,
  EllipsisIcon,
  PlusIcon,
  SearchIcon,
  StarIcon
} from 'lucide-react';
import { useEffect, useState, type ReactNode } from 'react';
import { toast } from 'sonner';
import { AppFrame } from '~/components/app-frame';
import { arrivalText } from '~/components/save-status';
import { ConfirmEmail } from '~/components/confirm-email';
import { NameDialog, SureDialog } from '~/components/small-dialogs';
import { Button } from '~/components/ui/button';
import { Input } from '~/components/ui/field';
import {
  Menu,
  MenuContent,
  MenuItem,
  MenuLabel,
  MenuLine,
  MenuTrigger
} from '~/components/ui/menu';
import { useFilePicker } from '~/files/opening';
import type { ArrivalState } from '~/files/arrivals';
import { useArrivals } from '~/files/use-arrivals';
import { useWorkspaceFiles } from '~/files/use-workspace-files';
import { count, dateTime, recent } from '~/lib/format';
import { cn } from '~/lib/utils';
import { config } from '~/quadrille.config';
import {
  copyWorkbook,
  createFolder,
  deleteFolder,
  deleteWorkbook,
  listFolders,
  listWorkbooks,
  moveWorkbook,
  renameFolder,
  renameWorkbook,
  starWorkbook,
  trashWorkbook
} from '~/server/functions';
import { seo } from '~/utils/seo';

type Sort = 'name' | 'owner' | 'updated';
type Search = {
  view?: 'starred' | 'trash';
  folder?: string;
  q?: string;
  sort?: Sort;
  dir?: 'asc' | 'desc';
  page?: number;
};

const oneOf = <T extends string>(value: unknown, ...options: T[]) =>
  options.includes(value as T) ? (value as T) : undefined;

export const Route = createFileRoute('/dashboard/')({
  validateSearch: (s): Search => {
    const page = Number(s.page);
    const search: Search = {
      view: oneOf(s.view, 'starred', 'trash'),
      folder: typeof s.folder === 'string' ? s.folder : undefined,
      q: s.q ? String(s.q).slice(0, 120) : undefined,
      sort: oneOf(s.sort, 'name', 'owner', 'updated'),
      dir: oneOf(s.dir, 'asc', 'desc'),
      page: Number.isInteger(page) && page > 0 ? page : undefined
    };
    return Object.fromEntries(
      Object.entries(search).filter(([, v]) => v !== undefined)
    );
  },
  head: () => seo({ title: `Workbooks — ${config.name}`, noindex: true }),
  component: WorkbooksPage
});

type Row = Awaited<ReturnType<typeof listWorkbooks>>['rows'][number];
type Asking =
  | { what: 'new-folder' }
  | { what: 'rename-folder' | 'delete-folder'; id: string; name: string }
  | { what: 'rename' | 'delete'; id: string; name: string };

function WorkbooksPage() {
  const { user, workspace, workspaces } = Route.useRouteContext();
  const search = Route.useSearch();
  const navigate = useNavigate({ from: '/dashboard/' });
  const queries = useQueryClient();
  const canEdit = workspace.role !== 'viewer';
  const { create } = useWorkspaceFiles(
    user.id,
    canEdit ? workspace.id : null,
    search.folder ?? null
  );
  const pick = useFilePicker();
  const [asking, setAsking] = useState<Asking | null>(null);
  const [typed, setTyped] = useState(search.q ?? '');
  const [here, setHere] = useState(0);
  // Files that are still uploaded, above those the server knows.
  const arrivals = useArrivals(user.id).filter((a) => a.workspaceId === workspace.id);
  const arrived = arrivals.filter((a) => a.status === 'done').length;
  const kept = arrivals.filter((a) => a.status === 'kept-here').length;

  const sort = search.sort ?? 'updated';
  const direction = search.dir ?? (sort === 'updated' ? 'desc' : 'asc');
  const view = search.view ?? 'all';
  const input = {
    workspaceId: workspace.id,
    view,
    folderId: search.folder ?? null,
    search: search.q ?? '',
    sort,
    direction,
    page: search.page ?? 0
  } as const;
  const list = useQuery({
    queryKey: ['workbooks', input],
    queryFn: () => listWorkbooks({ data: input }),
    placeholderData: keepPreviousData,
    refetchOnWindowFocus: true
  });
  const folders = useQuery({
    queryKey: ['folders', workspace.id],
    queryFn: () => listFolders({ data: { workspaceId: workspace.id } })
  });
  const folder = folders.data?.find((f) => f.id === search.folder);

  // Typing searches on the server a moment later.
  useEffect(() => {
    if (typed === (search.q ?? '')) return;
    const timer = setTimeout(
      () =>
        void navigate({
          search: (s) => ({ ...s, q: typed.trim() || undefined, page: undefined }),
          replace: true
        }),
      250
    );
    return () => clearTimeout(timer);
  }, [typed, search.q, navigate]);

  useEffect(() => {
    void import('~/files/local-store')
      .then(({ listLocal }) => listLocal())
      .then((found) => setHere(found.length))
      .catch(() => {});
  }, [kept]);

  useEffect(() => {
    if (!arrived) return;
    void queries.invalidateQueries({ queryKey: ['workbooks'] });
    void queries.invalidateQueries({ queryKey: ['folders'] });
  }, [arrived, queries]);

  const act = async (what: () => Promise<unknown>, done?: string) => {
    try {
      await what();
      if (done) toast(done);
    } catch (error) {
      toast(error instanceof Error ? error.message : 'That didn’t work.');
    }
    await Promise.all([
      queries.invalidateQueries({ queryKey: ['workbooks'] }),
      queries.invalidateQueries({ queryKey: ['folders'] })
    ]);
  };

  const go = (next: Search) =>
    void navigate({ search: { ws: workspace.id, ...next } });
  const sortBy = (next: Sort) =>
    void navigate({
      search: (s) => ({
        ...s,
        sort: next,
        dir:
          next === sort
            ? direction === 'asc'
              ? 'desc'
              : 'asc'
            : next === 'updated'
              ? 'desc'
              : 'asc',
        page: undefined
      })
    });

  const title =
    view === 'trash'
      ? 'Trash'
      : view === 'starred'
        ? 'Starred'
        : (folder?.name ?? 'All workbooks');
  const rows = list.data?.rows ?? [];
  const arriving = arrivals.filter(
    (a) =>
      // An arrived one stays until a newer list shows it.
      (a.status === 'done'
        ? list.dataUpdatedAt < a.arrivedAt! && !rows.some((r) => r.id === a.id)
        : a.status !== 'kept-here') &&
      view === 'all' &&
      (input.search
        ? a.name.toLowerCase().includes(input.search.trim().toLowerCase())
        : !input.folderId || a.folderId === input.folderId) &&
      input.page === 0
  );
  const total = list.data?.total ?? 0;
  const pageSize = list.data?.pageSize ?? config.lists.pageSize;
  const page = input.page;
  const places = [
    { label: 'All workbooks', on: view === 'all' && !search.folder, go: {} },
    { label: 'Starred', on: view === 'starred', go: { view: 'starred' } },
    { label: 'Trash', on: view === 'trash', go: { view: 'trash' } }
  ] satisfies { label: string; on: boolean; go: Search }[];

  return (
    <AppFrame
      workspace={workspace}
      workspaces={workspaces}
      user={user}
      onNew={create}
      side={
        <nav aria-label='Folders' className='text-[13px]'>
          {places.map((p) => (
            <Place key={p.label} on={p.on} onClick={() => go(p.go)}>
              {p.label}
            </Place>
          ))}
          <div className='mt-5 flex h-7 items-center justify-between pr-2 pl-4 text-xs font-medium text-soft'>
            Folders
            {canEdit ? (
              <Button
                variant='ghost'
                size='icon'
                aria-label='New folder'
                onClick={() => setAsking({ what: 'new-folder' })}
              >
                <PlusIcon />
              </Button>
            ) : null}
          </div>
          {folders.data?.map((f) => (
            <Place
              key={f.id}
              on={f.id === search.folder}
              onClick={() => go({ folder: f.id })}
              number={f.workbooks}
            >
              {f.name}
            </Place>
          ))}
          {folders.data?.length === 0 ? (
            <p className='px-4 py-1 text-soft'>None yet</p>
          ) : null}
        </nav>
      }
    >
      {!user.emailVerified ? <ConfirmEmail email={user.email} /> : null}
      {here > 0 ? (
        <p className='flex flex-wrap items-center gap-x-3 border-b bg-desk px-4 py-2 text-[13px]'>
          {count(here, 'workbook')} {here === 1 ? 'is' : 'are'} only in this
          browser.
          <Link
            to='/dashboard/keep'
            search={{ ws: workspace.id }}
            className='font-medium text-pen underline underline-offset-3'
          >
            Choose what to upload
          </Link>
        </p>
      ) : null}
      <div className='flex flex-wrap items-center gap-2 px-4 pt-4 pb-3'>
        <h1 className='mr-auto font-heading text-2xl max-md:w-full'>{title}</h1>
        {folder && canEdit ? (
          <Menu>
            <MenuTrigger asChild>
              <Button variant='ghost' size='icon' aria-label='Folder menu'>
                <EllipsisIcon />
              </Button>
            </MenuTrigger>
            <MenuContent align='end'>
              <MenuItem
                onSelect={() => setAsking({ what: 'rename-folder', ...folder })}
              >
                Rename the folder
              </MenuItem>
              <MenuItem
                danger
                onSelect={() => setAsking({ what: 'delete-folder', ...folder })}
              >
                Delete the folder
              </MenuItem>
            </MenuContent>
          </Menu>
        ) : null}
        <label className='relative min-w-0 max-md:w-full'>
          <span className='sr-only'>Search workbooks</span>
          <SearchIcon className='pointer-events-none absolute top-2 left-2 size-3.5 text-soft' />
          <Input
            type='search'
            placeholder='Search by name'
            value={typed}
            onChange={(e) => setTyped(e.target.value)}
            className='h-[30px] pl-7 md:w-52'
          />
        </label>
        <div className='md:hidden'>
          <Menu>
            <MenuTrigger asChild>
              <Button variant='outline' size='sm' className='h-[30px]'>
                Folders
              </Button>
            </MenuTrigger>
            <MenuContent align='end'>
              {places.map((p) => (
                <MenuItem key={p.label} onSelect={() => go(p.go)}>
                  {p.label}
                </MenuItem>
              ))}
              <MenuLine />
              {folders.data?.map((f) => (
                <MenuItem key={f.id} onSelect={() => go({ folder: f.id })}>
                  {f.name}
                </MenuItem>
              ))}
              {canEdit ? (
                <MenuItem onSelect={() => setAsking({ what: 'new-folder' })}>
                  New folder
                </MenuItem>
              ) : null}
            </MenuContent>
          </Menu>
        </div>
        {canEdit ? (
          <>
            <Button variant='outline' size='sm' className='h-[30px]' onClick={pick}>
              Open a file
            </Button>
            <Button size='sm' className='h-[30px]' onClick={create}>
              New workbook
            </Button>
          </>
        ) : null}
      </div>

      {list.isError ? (
        <div role='alert' className='border-y px-4 py-8 text-sm'>
          <p className='font-medium'>The list didn’t load</p>
          <p className='mt-1 text-soft'>
            Check your connection. Nothing is lost.
          </p>
          <Button
            variant='outline'
            size='sm'
            className='mt-3'
            onClick={() => void list.refetch()}
          >
            Try again
          </Button>
        </div>
      ) : (
        <table className='w-full table-fixed border-y text-left text-[13px]'>
          <colgroup>
            <col className='w-10' />
            <col />
            <col className='w-32 max-lg:hidden' />
            <col className='w-36 max-md:hidden' />
            <col className='w-44 max-sm:w-28' />
            <col className='w-10' />
          </colgroup>
          <thead>
            <tr className='h-8 border-b border-line-strong bg-desk'>
              <th>
                <span className='sr-only'>Star</span>
              </th>
              <SortHead label='Name' id='name' {...{ sort, direction, sortBy }} />
              <th className='px-2 font-medium max-lg:hidden'>Folder</th>
              <SortHead
                label='Owner'
                id='owner'
                className='max-md:hidden'
                {...{ sort, direction, sortBy }}
              />
              <SortHead
                label={view === 'trash' ? 'Deleted' : 'Last change'}
                id='updated'
                {...{ sort, direction, sortBy }}
              />
              <th>
                <span className='sr-only'>Actions</span>
              </th>
            </tr>
          </thead>
          <tbody
            className={cn(
              '[&>tr]:border-b [&>tr:last-child]:border-b-0 [&>tr:nth-child(5n)]:border-b-line-strong',
              list.isPlaceholderData && 'opacity-60'
            )}
          >
            {list.isPending
              ? Array.from({ length: 10 }, (_, i) => (
                  <tr key={i} className='h-8' aria-hidden>
                    <td colSpan={4} />
                    <td className='max-lg:hidden' />
                    <td className='max-md:hidden' />
                  </tr>
                ))
              : null}
            {arriving.map((a) => (
              <ArrivingRow
                key={a.id}
                arrival={a}
                folder={folders.data?.find((f) => f.id === a.folderId)?.name}
                owner={user.name}
              />
            ))}
            {rows.map((row) => (
              <WorkbookRow
                key={row.id}
                row={row}
                trash={view === 'trash'}
                canEdit={canEdit}
                folders={folders.data ?? []}
                onAsk={setAsking}
                act={act}
              />
            ))}
          </tbody>
        </table>
      )}
      {list.isPending ? (
        <p role='status' className='sr-only'>
          Loading workbooks
        </p>
      ) : null}
      {list.isSuccess && rows.length + arriving.length === 0 ? (
        <Empty
          view={view}
          searching={!!search.q}
          inFolder={!!folder}
          canEdit={canEdit}
          onPick={pick}
        />
      ) : null}
      {total > pageSize ? (
        <div className='flex items-center gap-3 px-4 py-3 text-[13px] text-soft'>
          {page * pageSize + 1} to {Math.min(total, (page + 1) * pageSize)} of{' '}
          {total.toLocaleString('en-US')}
          <Button
            variant='outline'
            size='sm'
            disabled={page === 0}
            onClick={() =>
              void navigate({ search: (s) => ({ ...s, page: page - 1 || undefined }) })
            }
          >
            Previous
          </Button>
          <Button
            variant='outline'
            size='sm'
            disabled={(page + 1) * pageSize >= total}
            onClick={() =>
              void navigate({ search: (s) => ({ ...s, page: page + 1 }) })
            }
          >
            Next
          </Button>
        </div>
      ) : null}

      {asking?.what === 'new-folder' ||
      asking?.what === 'rename-folder' ||
      asking?.what === 'rename' ? (
        <NameDialog
          title={
            asking.what === 'new-folder'
              ? 'New folder'
              : asking.what === 'rename'
                ? 'Rename the workbook'
                : 'Rename the folder'
          }
          name={'name' in asking ? asking.name : ''}
          action={asking.what === 'new-folder' ? 'Create' : 'Rename'}
          onClose={() => setAsking(null)}
          onName={(name) =>
            act(() =>
              asking.what === 'new-folder'
                ? createFolder({ data: { workspaceId: workspace.id, name } })
                : asking.what === 'rename'
                  ? renameWorkbook({ data: { id: asking.id, name } })
                  : renameFolder({
                      data: { workspaceId: workspace.id, folderId: asking.id, name }
                    })
            )
          }
        />
      ) : null}
      {asking?.what === 'delete-folder' ? (
        <SureDialog
          title={`Delete “${asking.name}”?`}
          message='The workbooks inside stay. You’ll find them under All workbooks.'
          action='Delete the folder'
          onClose={() => setAsking(null)}
          onSure={async () => {
            await act(() =>
              deleteFolder({
                data: { workspaceId: workspace.id, folderId: asking.id }
              })
            );
            go({});
          }}
        />
      ) : null}
      {asking?.what === 'delete' ? (
        <SureDialog
          title={`Delete “${asking.name}” for good?`}
          message='Its versions, stamps, and the file it came from are deleted too. This can’t be undone.'
          action='Delete for good'
          onClose={() => setAsking(null)}
          onSure={() => act(() => deleteWorkbook({ data: { id: asking.id } }))}
        />
      ) : null}
    </AppFrame>
  );
}

function Place({
  on,
  number,
  onClick,
  children
}: {
  on: boolean;
  number?: number;
  onClick: () => void;
  children: ReactNode;
}) {
  return (
    <button
      type='button'
      aria-current={on ? 'page' : undefined}
      onClick={onClick}
      className='flex h-7 w-full cursor-pointer items-center gap-2 pr-3.5 pl-4 text-left hover:bg-wash focus-visible:outline-offset-[-2px] aria-[current=page]:bg-wash aria-[current=page]:font-semibold'
    >
      <span className='min-w-0 flex-1 truncate'>{children}</span>
      {number !== undefined ? <span className='text-soft'>{number}</span> : null}
    </button>
  );
}

function SortHead({
  label,
  id,
  sort,
  direction,
  sortBy,
  className
}: {
  label: string;
  id: Sort;
  sort: Sort;
  direction: 'asc' | 'desc';
  sortBy: (sort: Sort) => void;
  className?: string;
}) {
  const on = sort === id;
  const Arrow = direction === 'asc' ? ArrowUpIcon : ArrowDownIcon;
  return (
    <th
      aria-sort={on ? (direction === 'asc' ? 'ascending' : 'descending') : undefined}
      className={cn('p-0 font-medium', className)}
    >
      <button
        type='button'
        onClick={() => sortBy(id)}
        className='flex h-8 w-full cursor-pointer items-center gap-1 px-2 text-left hover:bg-wash focus-visible:outline-offset-[-2px]'
      >
        {label}
        {on ? <Arrow className='size-3' /> : null}
      </button>
    </th>
  );
}

/** A workbook that opens from this browser while it's uploaded */
function ArrivingRow({
  arrival,
  folder,
  owner
}: {
  arrival: ArrivalState;
  folder: string | undefined;
  owner: string;
}) {
  const { id, name, status } = arrival;
  const [text, title] = arrivalText(arrival);
  const isStuck = status === 'failed' || status === 'offline';
  return (
    <tr className='h-8 hover:bg-wash max-sm:h-11'>
      <td />
      <td className='px-2'>
        <Link
          to='/dashboard/w/$id'
          params={{ id }}
          preload={false}
          className='block truncate py-1 font-medium hover:underline hover:underline-offset-3'
        >
          {name}
        </Link>
      </td>
      <td className='truncate px-2 text-soft max-lg:hidden'>{folder}</td>
      <td className='truncate px-2 text-soft max-md:hidden'>{owner}</td>
      <td className={cn('truncate px-2', isStuck ? 'text-destructive' : 'text-soft')}>
        <span role='status' title={title}>
          {text}
        </span>
      </td>
      <td>
        {isStuck ? (
          <Menu>
            <MenuTrigger asChild>
              <Button variant='ghost' size='icon' aria-label={`Actions for ${name}`}>
                <EllipsisIcon />
              </Button>
            </MenuTrigger>
            <MenuContent align='end' className='max-w-72'>
              <p className='px-3 py-1.5 text-soft'>{title}</p>
              <MenuLine />
              <MenuItem
                onSelect={() =>
                  void import('~/files/arrivals').then((m) => m.retryArrival(id))
                }
              >
                Try again now
              </MenuItem>
              <MenuItem
                onSelect={() =>
                  void import('~/files/arrivals')
                    .then((m) => m.keepHere(id))
                    .then(
                      () => toast(`“${name}” is only in this browser now.`),
                      () => toast('This browser is out of space.')
                    )
                }
              >
                Keep it only in this browser
              </MenuItem>
            </MenuContent>
          </Menu>
        ) : null}
      </td>
    </tr>
  );
}

function WorkbookRow({
  row,
  trash,
  canEdit,
  folders,
  onAsk,
  act
}: {
  row: Row;
  trash: boolean;
  canEdit: boolean;
  folders: { id: string; name: string }[];
  onAsk: (asking: Asking) => void;
  act: (what: () => Promise<unknown>, done?: string) => Promise<void>;
}) {
  const when = trash ? row.trashedAt! : row.updatedAt;
  const { id, name } = row;
  return (
    <tr className='h-8 hover:bg-wash max-sm:h-11'>
      <td className='text-center'>
        <Button
          variant='ghost'
          size='icon'
          aria-pressed={row.starred}
          aria-label={row.starred ? `Remove the star from ${name}` : `Star ${name}`}
          disabled={trash}
          onClick={() =>
            void act(() => starWorkbook({ data: { id, starred: !row.starred } }))
          }
          className='aria-pressed:bg-transparent'
        >
          <StarIcon
            className={row.starred ? 'fill-margin text-margin' : 'text-soft'}
            strokeWidth={1.5}
          />
        </Button>
      </td>
      <td className='px-2'>
        {trash ? (
          <span className='block truncate'>{name}</span>
        ) : (
          <Link
            to='/dashboard/w/$id'
            params={{ id }}
            preload={false}
            className='block truncate py-1 font-medium hover:underline hover:underline-offset-3'
          >
            {name}
            {row.shared ? (
              <span className='ml-2 font-normal text-soft'>Link on</span>
            ) : null}
          </Link>
        )}
      </td>
      <td className='truncate px-2 text-soft max-lg:hidden'>{row.folder}</td>
      <td className='truncate px-2 text-soft max-md:hidden'>
        {row.owner ?? 'Former member'}
      </td>
      <td className='truncate px-2 text-soft'>
        <time
          dateTime={new Date(when).toISOString()}
          title={`${dateTime(when)}, ${row.updatedBy}`}
          suppressHydrationWarning
        >
          {recent(when)}
        </time>
      </td>
      <td>
        {canEdit ? (
          <Menu>
            <MenuTrigger asChild>
              <Button variant='ghost' size='icon' aria-label={`Actions for ${name}`}>
                <EllipsisIcon />
              </Button>
            </MenuTrigger>
            <MenuContent align='end'>
              {trash ? (
                <>
                  <MenuItem
                    onSelect={() =>
                      void act(
                        () => trashWorkbook({ data: { id, trashed: false } }),
                        `“${name}” is back.`
                      )
                    }
                  >
                    Put back
                  </MenuItem>
                  <MenuItem
                    danger
                    onSelect={() => onAsk({ what: 'delete', id, name })}
                  >
                    Delete for good
                  </MenuItem>
                </>
              ) : (
                <>
                  <MenuItem onSelect={() => onAsk({ what: 'rename', id, name })}>
                    Rename
                  </MenuItem>
                  <MenuItem
                    onSelect={() =>
                      void act(() => copyWorkbook({ data: { id } }), 'Copied.')
                    }
                  >
                    Make a copy
                  </MenuItem>
                  <MenuItem asChild>
                    <Link to='/dashboard/w/$id/versions' params={{ id }}>
                      Versions
                    </Link>
                  </MenuItem>
                  {folders.length ? (
                    <>
                      <MenuLine />
                      <MenuLabel>Move to</MenuLabel>
                      {[{ id: null, name: 'No folder' }, ...folders]
                        .filter((f) => f.id !== row.folderId)
                        .slice(0, 12)
                        .map((f) => (
                          <MenuItem
                            key={f.id}
                            onSelect={() =>
                              void act(() =>
                                moveWorkbook({ data: { id, folderId: f.id } })
                              )
                            }
                          >
                            {f.name}
                          </MenuItem>
                        ))}
                    </>
                  ) : null}
                  <MenuLine />
                  <MenuItem
                    danger
                    onSelect={() =>
                      void act(
                        () => trashWorkbook({ data: { id, trashed: true } }),
                        `“${name}” is in Trash for ${config.trash.keepDays} days.`
                      )
                    }
                  >
                    Move to Trash
                  </MenuItem>
                </>
              )}
            </MenuContent>
          </Menu>
        ) : null}
      </td>
    </tr>
  );
}

function Empty({
  view,
  searching,
  inFolder,
  canEdit,
  onPick
}: {
  view: 'all' | 'starred' | 'trash';
  searching: boolean;
  inFolder: boolean;
  canEdit: boolean;
  onPick: () => void;
}) {
  const [title, text] = searching
    ? ['No workbook has this in its name', 'Search looks at names in every folder.']
    : view === 'trash'
      ? ['Trash is empty', `Deleted workbooks stay here for ${config.trash.keepDays} days.`]
      : view === 'starred'
        ? ['Nothing starred', 'Star a workbook to find it here.']
        : inFolder
          ? ['This folder is empty', 'Move workbooks here from their menu, or drop a file.']
          : ['No workbooks yet', 'Drop an .xlsx file anywhere on this page.'];
  return (
    <div className='px-4 py-10 text-sm'>
      <p className='font-medium'>{title}</p>
      <p className='mt-1 text-soft'>{text}</p>
      {view === 'all' && !searching && canEdit ? (
        <Button className='mt-4' size='sm' onClick={onPick}>
          Open a file
        </Button>
      ) : null}
    </div>
  );
}
