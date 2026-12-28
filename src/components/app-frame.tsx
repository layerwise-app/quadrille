import { Link } from '@tanstack/react-router';
import { useTheme } from 'next-themes';
import type { ReactNode } from 'react';
import { signOut } from '~/lib/auth-client';
import { config } from '~/quadrille.config';
import type { listWorkspaces } from '~/server/functions';
import { Logo } from './logo';
import {
  Menu,
  MenuCheck,
  MenuContent,
  MenuItem,
  MenuLabel,
  MenuLine,
  MenuTrigger
} from './ui/menu';
import { Button } from './ui/button';
import { ChevronDownIcon } from 'lucide-react';

export type Workspace = Awaited<ReturnType<typeof listWorkspaces>>[number];

const TABS = [
  { to: '/dashboard', label: 'Workbooks' },
  { to: '/dashboard/members', label: 'Members' },
  { to: '/dashboard/settings', label: 'Settings' }
] as const;

/** The frame around every signed-in page except a workbook itself. */
export function AppFrame({
  workspace,
  workspaces,
  user,
  side,
  children
}: {
  workspace: Workspace;
  workspaces: Workspace[];
  user: { name: string; email: string };
  /** What stands left of the margin line on wide screens */
  side?: ReactNode;
  children: ReactNode;
}) {
  const { resolvedTheme, setTheme } = useTheme();
  const search = { ws: workspace.id };
  return (
    <div className='flex min-h-dvh flex-col'>
      <header className='sticky top-0 z-20 flex h-11 shrink-0 items-center border-b border-line-strong bg-paper'>
        <Link
          to='/dashboard'
          search={search}
          aria-label='All workbooks'
          className='flex h-full w-[46px] shrink-0 items-center justify-center hover:bg-wash focus-visible:outline-offset-[-2px]'
        >
          <Logo className='size-6' />
        </Link>
        <span className='h-full w-[1.5px] shrink-0 bg-margin max-md:hidden' />
        <Menu>
          <MenuTrigger asChild>
            <Button
              variant='ghost'
              size='sm'
              className='ml-1.5 min-w-0 shrink font-semibold'
            >
              <span className='truncate'>{workspace.name}</span>
              <ChevronDownIcon className='size-3.5!' />
            </Button>
          </MenuTrigger>
          <MenuContent>
            <MenuLabel>Workspaces</MenuLabel>
            {workspaces.map((w) => (
              <MenuItem key={w.id} asChild>
                <Link
                  to='/dashboard'
                  search={{ ws: w.id }}
                  className={w.id === workspace.id ? 'font-semibold' : undefined}
                >
                  {w.name}
                </Link>
              </MenuItem>
            ))}
          </MenuContent>
        </Menu>
        <nav
          aria-label='Workspace'
          className='ml-2 flex h-full items-stretch max-md:hidden'
        >
          {TABS.map((tab) => (
            <Link
              key={tab.to}
              to={tab.to}
              search={search}
              activeOptions={{ exact: true, includeSearch: false }}
              className='flex items-center border-b-2 border-transparent px-3 text-[13px] text-soft hover:text-ink focus-visible:outline-offset-[-2px] data-[status=active]:border-ink data-[status=active]:font-medium data-[status=active]:text-ink'
            >
              {tab.label}
            </Link>
          ))}
        </nav>
        <span className='flex-1' />
        <Menu>
          <MenuTrigger asChild>
            <Button variant='ghost' size='sm' className='mr-2 max-w-48'>
              <span className='truncate'>{user.name}</span>
              <ChevronDownIcon className='size-3.5!' />
            </Button>
          </MenuTrigger>
          <MenuContent align='end'>
            <MenuLabel>{user.email}</MenuLabel>
            <MenuItem asChild>
              <Link to='/dashboard/settings' search={search}>
                Settings
              </Link>
            </MenuItem>
            <MenuItem asChild>
              <Link to='/dashboard/keep' search={search}>
                Workbooks in this browser
              </Link>
            </MenuItem>
            {config.features.darkTheme ? (
              <MenuCheck
                checked={resolvedTheme === 'dark'}
                onCheckedChange={(on) => setTheme(on === true ? 'dark' : 'light')}
              >
                Dark paper
              </MenuCheck>
            ) : null}
            <MenuLine />
            <MenuItem
              onSelect={() =>
                void signOut().then(() => window.location.assign('/'))
              }
            >
              Sign out
            </MenuItem>
            <MenuLine />
            <MenuItem asChild>
              <a
                href='https://layerwise.app'
                target='_blank'
                rel='noopener'
                className='text-soft'
              >
                Powered by Layerwise
              </a>
            </MenuItem>
          </MenuContent>
        </Menu>
      </header>
      <div className='ledger flex flex-1 [--gutter:0.875rem] md:[--gutter:13rem]'>
        <div className='w-(--gutter) shrink-0'>
          <div className='sticky top-11 py-5 max-md:hidden'>{side}</div>
        </div>
        <main className='min-w-0 flex-1 pb-20 md:pb-10'>{children}</main>
      </div>
      <nav
        aria-label='Workspace'
        className='fixed inset-x-0 bottom-0 z-20 flex h-12 border-t border-line-strong bg-paper pb-[env(safe-area-inset-bottom)] md:hidden'
      >
        {TABS.map((tab) => (
          <Link
            key={tab.to}
            to={tab.to}
            search={search}
            activeOptions={{ exact: true, includeSearch: false }}
            className='flex flex-1 items-center justify-center text-sm text-soft focus-visible:outline-offset-[-2px] data-[status=active]:font-semibold data-[status=active]:text-ink'
          >
            {tab.label}
          </Link>
        ))}
      </nav>
    </div>
  );
}

/** 1 part of a page: its name left of the margin line, its content right. */
export function LedgerRow({
  title,
  about,
  children
}: {
  title: string;
  about?: ReactNode;
  children: ReactNode;
}) {
  return (
    <section className='relative border-b px-4 py-6 md:px-6'>
      <div className='md:absolute md:top-6 md:right-full md:w-52 md:pr-5 md:pl-4'>
        <h2 className='text-sm font-semibold'>{title}</h2>
        {about ? (
          <p className='mt-1 text-[13px] text-pretty text-soft'>{about}</p>
        ) : null}
      </div>
      <div className='max-w-2xl max-md:mt-4'>{children}</div>
    </section>
  );
}
