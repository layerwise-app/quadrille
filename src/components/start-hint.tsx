import { Link } from '@tanstack/react-router';
import { useEffect, useRef, type ReactNode } from 'react';
import { SHEET_SHAPE } from './paper-grid';
import type { EditorSession } from '~/editor/session';
import { FILE_TYPES, useOpening } from '~/files/opening';
import { config } from '~/quadrille.config';
import { samples } from '~/samples';

/**
 * A note in the cells of an empty workbook. Each line stands in a row of the
 * sheet, and like any long text it covers the lines between the columns.
 */
export function StartHint({
  session,
  canSignIn
}: {
  session: EditorSession | null;
  canSignIn: boolean;
}) {
  const { openFile, openSample } = useOpening();
  const note = useRef<HTMLDivElement>(null);

  // It lies on the paper, so it moves with the cells.
  useEffect(
    () =>
      session?.followView(({ x, y, zoom }) => {
        if (!note.current) return;
        // The headings grow with the cells.
        const left = SHEET_SHAPE.left * (zoom - 1);
        const top = SHEET_SHAPE.top * (zoom - 1);
        note.current.style.transform = `translate(${left - x * zoom}px, ${top - y * zoom}px) scale(${zoom})`;
        note.current.parentElement!.style.clipPath = `inset(${top}px 0 0 ${left}px)`;
      }),
    [session]
  );

  return (
    <section
      aria-label='Start'
      className='start-hint pointer-events-none absolute inset-x-0 top-[88px] bottom-[37px] left-[46px] overflow-hidden text-[13px] max-md:top-12'
      onWheel={(event) => {
        const sheet = document.querySelector('.quadrille-editor canvas[id*="sheet-main"]');
        sheet?.dispatchEvent(new WheelEvent('wheel', event.nativeEvent));
      }}
    >
      <div ref={note} className='origin-top-left pt-10 pr-3 md:pl-40'>
        <h1 className='font-normal text-balance'>
          <Words>Open an Excel file, change it, and get the same file back.</Words>
        </h1>
        <p className='text-soft'>
          <Words>
            <span className='max-md:hidden'>Drop a file anywhere. It</span>
            <span className='md:hidden'>Your file</span> stays on this device.
          </Words>
        </p>
        <div className='mt-5'>
          <label className='hint-action'>
            <span>
              <u>Open a file</u>
              <kbd className='ml-3 font-sans text-soft max-md:hidden'>
                <span className='mac-only'>⌘O</span>
                <span className='not-mac'>Ctrl+O</span>
              </kbd>
            </span>
            <input
              data-open-file
              type='file'
              accept={FILE_TYPES}
              className='sr-only'
              onChange={(event) => {
                const file = event.target.files?.[0];
                event.target.value = '';
                if (file) openFile(file);
              }}
            />
          </label>
        </div>
        {config.features.samples ? (
          <>
            <p className='mt-5 text-soft'>
              <Words>Or try a sample</Words>
            </p>
            <ul className='flex max-w-[640px] flex-wrap gap-y-5'>
              {samples.map((sample) => (
                <li key={sample.id} className='w-40'>
                  <button
                    type='button'
                    data-sample={sample.id}
                    title={sample.about}
                    className='hint-action'
                    onClick={() => openSample(sample.id)}
                  >
                    <span>
                      <u>{sample.name}</u>
                    </span>
                  </button>
                </li>
              ))}
            </ul>
          </>
        ) : null}
        {canSignIn && config.features.accounts ? (
          <p className='mt-5'>
            <Link to='/sign-in' className='hint-action'>
              <span>
                <u>Sign in</u>
              </span>
            </Link>
          </p>
        ) : null}
      </div>
    </section>
  );
}

const Words = ({ children }: { children: ReactNode }) => (
  <span className='hint-words'>{children}</span>
);
