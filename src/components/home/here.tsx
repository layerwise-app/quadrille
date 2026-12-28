import { Link } from '@tanstack/react-router';
import { useCallback, useEffect, useState } from 'react';
import { SureDialog } from '~/components/small-dialogs';
import { Button } from '~/components/ui/button';
import type { LocalSummary } from '~/files/local-store';
import { recent } from '~/lib/format';

const AT_ONCE = 5;

/** Workbooks this browser keeps, for coming back to. */
export function InThisBrowser() {
  const [books, setBooks] = useState<LocalSummary[]>([]);
  const [all, setAll] = useState(false);
  const [removing, setRemoving] = useState<LocalSummary | null>(null);
  const read = useCallback(
    () =>
      import('~/files/local-store')
        .then(({ listLocal }) => listLocal())
        // Without storage, such as in some private windows, there are none.
        .then(setBooks, () => {}),
    []
  );
  useEffect(() => void read(), [read]);
  if (!books.length) return null;
  return (
    <div className='relative'>
      <h2 className='mb-1.5 w-fit bg-paper text-sm font-semibold md:absolute md:top-2.5 md:right-[calc(100%+2.5rem)] md:mb-0 md:w-[calc(var(--gutter)-2.25rem)] md:bg-transparent'>
        In this browser
      </h2>
      <ul className='border border-line-strong bg-paper text-sm'>
        {(all ? books : books.slice(0, AT_ONCE)).map((book) => (
          <li
            key={book.id}
            className='flex h-10 items-center border-b last:border-b-0 hover:bg-wash'
          >
            <Link
              to='/sheet/$id'
              params={{ id: book.id }}
              className='flex h-full min-w-0 flex-1 items-center gap-4 px-3 focus-visible:outline-offset-[-2px]'
            >
              <span className='min-w-0 flex-1 truncate font-medium'>
                {book.name}
              </span>
              <span className='shrink-0 text-[13px] text-soft'>
                {recent(book.updatedAt)}
              </span>
            </Link>
            <Button
              variant='ghost'
              size='sm'
              className='mr-1.5 text-soft'
              aria-label={`Remove ${book.name}`}
              onClick={() => setRemoving(book)}
            >
              Remove
            </Button>
          </li>
        ))}
        {!all && books.length > AT_ONCE ? (
          <li className='flex h-10 items-center px-1.5'>
            <Button variant='ghost' size='sm' onClick={() => setAll(true)}>
              Show all {books.length}
            </Button>
          </li>
        ) : null}
      </ul>
      {removing ? (
        <SureDialog
          title={`Remove “${removing.name}”?`}
          message='It’s only in this browser, so it can’t be brought back. Download it first if you need it.'
          action='Remove'
          onClose={() => setRemoving(null)}
          onSure={async () => {
            const { removeLocal } = await import('~/files/local-store');
            await removeLocal(removing.id);
            await read();
          }}
        />
      ) : null}
    </div>
  );
}
