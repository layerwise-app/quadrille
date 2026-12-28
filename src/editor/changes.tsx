import { Undo2Icon } from 'lucide-react';
import { useCallback, useEffect, useState, type ReactNode } from 'react';
import { Button } from '~/components/ui/button';
import { listChanges } from '~/files/client';
import { count } from '~/lib/format';
import { parseCell } from '~/xlsx/refs';
import type { Change } from '~/xlsx/types';
import { Panel } from './panel';
import type { EditorSession } from './session';

type Listed = Awaited<ReturnType<typeof listChanges>>;

function Line({
  change,
  session,
  action
}: {
  change: Change;
  session: EditorSession;
  action?: ReactNode;
}) {
  return (
    <div className='group flex items-start gap-1 pr-2 hover:bg-wash'>
      <button
        type='button'
        disabled={!change.ref}
        onClick={() => {
          const [row, column] = parseCell(
            change.ref.split(/[:, ]/)[0]!
          );
          session.goTo(change.sheetId, { row, column });
        }}
        className='grid min-w-0 flex-1 cursor-pointer grid-cols-[4.25rem_1fr] py-1.5 pl-4 text-left focus-visible:outline-offset-[-2px] disabled:cursor-default'
      >
        <span className='truncate pr-1 font-medium'>
          {change.ref || 'Sheet'}
        </span>
        <span className='min-w-0 border-l-[1.5px] border-l-margin pl-2.5'>
          <span
            className='block truncate text-soft line-through decoration-line-strong'
            title={change.before}
          >
            {change.before || '(empty)'}
          </span>
          <span className='block truncate' title={change.after}>
            {change.after || '(empty)'}
          </span>
        </span>
      </button>
      {action}
    </div>
  );
}

/** Each change since the file was opened; any line can be put back. */
export function Changes({
  session,
  version,
  original,
  canEdit,
  canDownload,
  onDownload,
  onClose
}: {
  session: EditorSession;
  /** Changes when the workbook does */
  version: number;
  original: Uint8Array | null;
  canEdit: boolean;
  canDownload: boolean;
  onDownload: () => Promise<void>;
  onClose: () => void;
}) {
  const [listed, setListed] = useState<Listed | null>(null);
  const [busy, setBusy] = useState<string | null>(null);
  const [failed, setFailed] = useState(false);

  useEffect(() => {
    if (!original) return;
    let current = true;
    const timer = setTimeout(() => {
      listChanges(session.writeInput(original)).then(
        (next) => {
          if (!current) return;
          setListed(next);
          setFailed(false);
        },
        () => current && setFailed(true)
      );
    }, 250);
    return () => {
      current = false;
      clearTimeout(timer);
    };
  }, [session, version, original]);

  const putBack = useCallback(
    async (change: Change) => {
      setBusy(change.id);
      await session.revert(change);
      setBusy(null);
    },
    [session]
  );

  const changes = listed?.changes ?? [];
  const edits = changes.filter((c) => c.kind !== 'custom-function');
  // Cells that nobody changed, but that the file gets as plain values.
  const asValues = changes.filter((c) => c.kind === 'custom-function');
  const groups = new Map<string, Change[]>();
  for (const change of edits)
    groups.set(change.sheetName, [
      ...(groups.get(change.sheetName) ?? []),
      change
    ]);

  return (
    <Panel
      title='Changes'
      onClose={onClose}
      footer={
        canDownload ? (
          <Button
            className='w-full'
            disabled={busy === 'download'}
            onClick={async () => {
              setBusy('download');
              await onDownload();
              setBusy(null);
            }}
          >
            {busy === 'download' ? 'Writing the file' : 'Download .xlsx'}
          </Button>
        ) : (
          <p className='text-soft'>
            Whoever shared this workbook turned off downloads.
          </p>
        )
      }
    >
      {!original ? (
        <p className='px-4 py-3 text-pretty text-soft'>
          This workbook was made here, so there’s no earlier file to compare it
          with. Download writes a new .xlsx file.
        </p>
      ) : failed ? (
        <p role='alert' className='px-4 py-3 text-pretty text-destructive'>
          The changes couldn’t be listed. Reload the page and try again. Your
          work is kept.
        </p>
      ) : !listed ? (
        <p role='status' className='px-4 py-3 text-soft'>
          Comparing with the file you opened.
        </p>
      ) : changes.length === 0 ? (
        <p className='px-4 py-3 text-pretty text-soft'>
          Nothing has changed. Download gives you the same file, byte for byte.
        </p>
      ) : (
        <>
          <p className='border-b px-4 py-3 text-pretty text-soft'>
            {edits.length
              ? `${count(edits.length, 'change')} will be written into your file. Everything else stays as it was.`
              : 'You haven’t changed anything yourself.'}
            {listed.recalculated
              ? ` ${count(listed.recalculated, 'result')} that depend${listed.recalculated === 1 ? 's' : ''} on them ${listed.recalculated === 1 ? 'is' : 'are'} updated too.`
              : ''}
          </p>
          {[...groups].map(([sheet, list]) => (
            <section key={sheet} className='border-b py-2 last:border-b-0'>
              <h3 className='px-4 py-1 font-semibold'>{sheet}</h3>
              {list.slice(0, 500).map((change) => (
                <Line
                  key={change.id}
                  change={change}
                  session={session}
                  action={
                    canEdit && change.revert ? (
                      <Button
                        variant='ghost'
                        size='icon'
                        className='mt-1'
                        disabled={busy !== null}
                        onClick={() => void putBack(change)}
                        aria-label={`Put back ${change.ref || change.before}`}
                        title='Put back'
                      >
                        <Undo2Icon />
                      </Button>
                    ) : null
                  }
                />
              ))}
              {list.length > 500 ? (
                <p className='px-4 py-1 text-soft'>
                  And {(list.length - 500).toLocaleString('en-US')} more on this
                  sheet.
                </p>
              ) : null}
            </section>
          ))}
          {asValues.length ? (
            <details className='py-2'>
              <summary className='cursor-pointer px-4 py-1 font-semibold'>
                {count(asValues.length, 'cell')} saved as{' '}
                {asValues.length === 1 ? 'a value' : 'values'}
              </summary>
              <p className='px-4 pt-1 pb-2 text-pretty text-soft'>
                {asValues.length === 1 ? 'This formula uses' : 'These formulas use'}{' '}
                a function that only this app has. The file gets the last value,
                not the function.
              </p>
              {asValues.slice(0, 500).map((change) => (
                <Line key={change.id} change={change} session={session} />
              ))}
            </details>
          ) : null}
        </>
      )}
    </Panel>
  );
}
