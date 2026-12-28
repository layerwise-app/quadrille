import { useEffect, useState } from 'react';
import { createPortal } from 'react-dom';
import { SheetTable, usedRange } from '~/components/sheet-table';
import { Button } from '~/components/ui/button';
import { Select } from '~/components/ui/field';
import { columnWidth } from '~/xlsx/geometry';
import type { Snapshot } from '~/xlsx/types';

/** Letter paper inside 0.5 in margins, in CSS pixels */
const PAGE = { portrait: 720, landscape: 960 };

/** A sheet on white paper, printed or saved as PDF by the browser. */
export function PrintView({
  snapshot,
  sheetId,
  name,
  onClose
}: {
  snapshot: Snapshot;
  sheetId: string;
  name: string;
  onClose: () => void;
}) {
  const sheet = snapshot.sheets[sheetId]!;
  const range = usedRange(snapshot, sheetId);
  let width = 0;
  for (let c = 0; range && c <= range.endColumn; c++)
    width += columnWidth(sheet, c);
  const [side, setSide] = useState<'portrait' | 'landscape'>(
    width > PAGE.portrait * 1.15 ? 'landscape' : 'portrait'
  );
  const scale = Math.min(1, PAGE[side] / Math.max(1, width));

  useEffect(() => {
    document.documentElement.classList.add('printing');
    const close = (event: KeyboardEvent) => {
      if (event.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', close);
    return () => {
      document.documentElement.classList.remove('printing');
      window.removeEventListener('keydown', close);
    };
  }, [onClose]);

  return createPortal(
    <div
      role='dialog'
      aria-modal
      aria-label={`Print ${sheet.name}`}
      className='print-view fixed inset-0 z-[1100] flex flex-col bg-desk'
    >
      <style>{`@page { size: letter ${side}; margin: 0.5in; }`}</style>
      <div className='flex min-h-12 shrink-0 flex-wrap items-center gap-2 border-b bg-paper px-4 py-2 print:hidden'>
        <h2 className='min-w-0 flex-1 truncate text-sm font-semibold'>
          Print “{sheet.name}”
        </h2>
        <Select
          aria-label='Paper direction'
          className='h-7 w-32 text-[13px]'
          value={side}
          onChange={(e) => setSide(e.target.value as typeof side)}
        >
          <option value='portrait'>Portrait</option>
          <option value='landscape'>Landscape</option>
        </Select>
        <Button size='sm' autoFocus onClick={() => window.print()}>
          Print or save as PDF
        </Button>
        <Button size='sm' variant='outline' onClick={onClose}>
          Close
        </Button>
      </div>
      <div className='min-h-0 flex-1 overflow-auto p-6 print:overflow-visible print:p-0'>
        <div
          className='mx-auto bg-white p-8 text-black shadow-panel print:m-0 print:p-0 print:shadow-none'
          style={{ width: PAGE[side] + 64 }}
        >
          <p className='mb-3 flex justify-between text-[9pt] text-[#555]'>
            <span>{name}</span>
            <span>{sheet.name}</span>
          </p>
          <div style={{ zoom: scale }}>
            <SheetTable snapshot={snapshot} sheetId={sheetId} />
          </div>
        </div>
      </div>
    </div>,
    document.body
  );
}
