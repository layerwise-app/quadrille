import { useState } from 'react';
import { Button } from '~/components/ui/button';
import { Logo } from '~/components/logo';
import { PaperGrid, SHEET_SHAPE, type GridShape } from '~/components/paper-grid';
import { useFilePicker, type Opening } from '~/files/opening';
import { cn } from '~/lib/utils';

/** The paper of the pages, before it becomes a sheet. */
const SQUARES: GridShape = {
  left: 46,
  top: 0,
  widths: [],
  defaultWidth: 20,
  rowHeight: 20
};

export function OpeningScreen({
  opening,
  onClose
}: {
  opening: Opening;
  onClose: () => void;
  onFile: (file: File) => void;
}) {
  const pick = useFilePicker();
  const { layout, refused } = opening;
  // The margin line starts where the page has its own.
  const [margin] = useState(
    () =>
      document.querySelector('[data-margin]')?.getBoundingClientRect().left ??
      SQUARES.left
  );
  const shape: GridShape = layout
    ? {
        ...SHEET_SHAPE,
        widths: layout.widths,
        defaultWidth: layout.defaultWidth,
        rowHeight: layout.rowHeight
      }
    : { ...SQUARES, left: margin };
  return (
    <div
      role='dialog'
      aria-modal
      aria-label={refused ? refused.title : `Opening ${opening.fileName}`}
      className={cn(
        'fixed inset-0 z-[1150] flex flex-col bg-paper transition-opacity duration-150',
        opening.settled && 'pointer-events-none opacity-0'
      )}
    >
      <div className='flex h-11 shrink-0 items-center border-b'>
        <span className='flex w-[46px] shrink-0 justify-center'>
          <Logo className='size-6' />
        </span>
        <span className='h-full w-[1.5px] bg-margin' />
        <p className='min-w-0 truncate px-3 text-sm font-semibold'>
          {opening.fileName.replace(/\.[^.]*$/, '')}
        </p>
      </div>
      <div className='h-[68px] shrink-0 border-b bg-desk max-md:h-8' />
      <div className='relative min-h-0 flex-1'>
        <PaperGrid
          shape={shape}
          headers={layout !== null}
          className='absolute inset-0 h-full w-full'
        />
        {refused ? (
          <div className='absolute top-1/4 left-1/2 w-[calc(100%-2rem)] max-w-md -translate-x-1/2 rounded-[3px] border border-line-strong border-t-2 border-t-margin bg-popover p-5 shadow-panel'>
            <h2 className='font-heading text-xl text-balance break-words'>
              {refused.title}
            </h2>
            <p className='mt-2 text-sm text-pretty' role='alert'>
              {refused.message}
            </p>
            <div className='mt-5 flex gap-2'>
              <Button onClick={pick}>Choose another file</Button>
              <Button variant='outline' onClick={onClose}>
                Close
              </Button>
            </div>
          </div>
        ) : (
          <div
            role='status'
            className='absolute bottom-6 left-1/2 flex w-[min(24rem,calc(100%-2rem))] -translate-x-1/2 items-center gap-4 rounded-[3px] border border-line-strong bg-popover px-4 py-3 text-[13px] shadow-panel'
          >
            <div className='min-w-0 flex-1'>
              <p className='truncate'>{opening.label}</p>
              <div className='mt-2 h-[3px] bg-line'>
                <div
                  className='h-full bg-pen transition-[width] duration-200'
                  style={{ width: `${Math.max(3, opening.progress * 100)}%` }}
                />
              </div>
            </div>
            <Button variant='outline' size='sm' onClick={onClose}>
              Cancel
            </Button>
          </div>
        )}
      </div>
    </div>
  );
}
