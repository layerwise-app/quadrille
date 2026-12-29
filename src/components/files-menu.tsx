import { Link, useParams, useRouterState } from '@tanstack/react-router';
import { XIcon } from 'lucide-react';
import { useState } from 'react';
import type { LocalSummary } from '~/files/local-store';
import { useNewWorkbook } from '~/files/new-workbook';
import { useFilePicker, useOpening } from '~/files/opening';
import { recent } from '~/lib/format';
import { modKey } from '~/lib/utils';
import { config } from '~/quadrille.config';
import { samples } from '~/samples';
import { Logo } from './logo';
import { PoweredBy } from './powered-by';
import { SureDialog } from './small-dialogs';
import {
  Menu,
  MenuContent,
  MenuItem,
  MenuLabel,
  MenuLine,
  MenuTrigger
} from './ui/menu';

const AT_ONCE = 5;

/** What the logo opens: ways to start, and the workbooks to go back to. */
export function FilesMenu({
  who,
  onNew,
  inEditor = true
}: {
  who: 'guest' | 'member' | 'unknown';
  /** Where a new workbook goes; without it, it's kept in this browser */
  onNew?: () => void;
  /** An editor is on the page, with a bottom bar and with shortcuts */
  inEditor?: boolean;
}) {
  const pick = useFilePicker();
  const { openSample } = useOpening();
  const newHere = useNewWorkbook();
  const isLocal = useRouterState({
    select: (s) => s.location.pathname.startsWith('/sheet/')
  });
  const { id } = useParams({ strict: false }) as { id?: string };
  const [books, setBooks] = useState<LocalSummary[]>([]);
  const [all, setAll] = useState(false);
  const [removing, setRemoving] = useState<LocalSummary | null>(null);

  const read = () =>
    import('~/files/local-store')
      .then(({ listLocal }) => listLocal())
      // Without storage, such as in some private windows, there are none.
      .then(setBooks, () => {});

  return (
    <>
      <Menu
        onOpenChange={(open) => {
          setAll(false);
          if (open) void read();
        }}
      >
        <MenuTrigger
          aria-label='Files'
          title='Files'
          className='flex h-full w-[46px] shrink-0 cursor-pointer items-center justify-center hover:bg-wash focus-visible:outline-offset-[-2px] aria-expanded:bg-wash'
        >
          <Logo className='size-6' />
        </MenuTrigger>
        <MenuContent sideOffset={0} className='w-72'>
          <MenuItem onSelect={onNew ?? newHere}>New workbook</MenuItem>
          <MenuItem onSelect={pick} shortcut={inEditor ? `${modKey()}O` : undefined}>
            Open a file
          </MenuItem>
          {who === 'member' ? (
            <MenuItem asChild>
              <Link to='/dashboard'>All workbooks</Link>
            </MenuItem>
          ) : null}
          {config.features.samples ? (
            <>
              <MenuLine />
              <MenuLabel>Samples</MenuLabel>
              {samples.map((sample) => (
                <MenuItem key={sample.id} onSelect={() => openSample(sample.id)}>
                  {sample.name}
                </MenuItem>
              ))}
            </>
          ) : null}
          {books.length ? (
            <>
              <MenuLine />
              <MenuLabel>In this browser</MenuLabel>
              {(all ? books : books.slice(0, AT_ONCE)).map((book) => (
                <div key={book.id} className='flex'>
                  <MenuItem asChild className='min-w-0 flex-1'>
                    <Link
                      to='/sheet/$id'
                      params={{ id: book.id }}
                      aria-current={isLocal && book.id === id ? 'page' : undefined}
                      className='aria-[current]:font-semibold'
                    >
                      <span className='min-w-0 flex-1 truncate'>{book.name}</span>
                      <span className='shrink-0 text-xs font-normal text-soft'>
                        {recent(book.updatedAt)}
                      </span>
                    </Link>
                  </MenuItem>
                  <MenuItem
                    asChild
                    aria-label={`Remove ${book.name}`}
                    className='w-9 shrink-0 justify-center px-0 text-soft data-highlighted:text-ink'
                    onSelect={() => setRemoving(book)}
                  >
                    <button type='button' title='Remove'>
                      <XIcon className='size-3.5' />
                    </button>
                  </MenuItem>
                </div>
              ))}
              {!all && books.length > AT_ONCE ? (
                <MenuItem
                  onSelect={(event) => {
                    event.preventDefault();
                    setAll(true);
                  }}
                >
                  Show all {books.length}
                </MenuItem>
              ) : null}
            </>
          ) : null}
          {who === 'guest' && config.features.accounts ? (
            <div className='md:hidden'>
              <MenuLine />
              <MenuItem asChild>
                <Link to='/sign-up'>Create an account</Link>
              </MenuItem>
            </div>
          ) : null}
          <div className={inEditor ? 'md:hidden' : undefined}>
            <MenuLine />
            <MenuItem asChild>
              <PoweredBy className='hover:no-underline' />
            </MenuItem>
          </div>
        </MenuContent>
      </Menu>
      {removing ? (
        <SureDialog
          title={`Remove “${removing.name}”?`}
          message='It’s only in this browser, so it can’t be brought back. Download it first if you need it.'
          action='Remove'
          onClose={() => setRemoving(null)}
          onSure={async () => {
            const [{ removeLocal }, { forgetUsed }] = await Promise.all([
              import('~/files/local-store'),
              import('~/files/last-used')
            ]);
            await removeLocal(removing.id);
            forgetUsed(removing.id);
            if (isLocal && removing.id === id) newHere();
          }}
        />
      ) : null}
    </>
  );
}
