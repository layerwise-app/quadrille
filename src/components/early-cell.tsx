import { useLayoutEffect, useRef, useSyncExternalStore } from 'react';
import { LAST_USED } from '~/files/last-used';
import { SHEET_SHAPE } from './paper-grid';
import script from './early.js?raw';

export type Early = {
  cells: { row: number; column: number; text: string }[];
  row: number;
  column: number;
  sample: string | null;
  file: File | null;
  composing: boolean;
  /** Its page is gone, or about to come back */
  isLeft?: boolean;
  field: HTMLTextAreaElement;
  end: () => void;
};
declare global {
  interface Window {
    quadrilleEarly?: {
      now: Early | null;
      begin: (root: Element, ...shape: number[]) => void;
    };
  }
}

const { left, top, defaultWidth, rowHeight } = SHEET_SHAPE;
const SHAPE = [left, top, defaultWidth, rowHeight];

/**
 * The selected cell of the frame. It's a real text field, so that typing,
 * pasting, and input methods work while the editor is still loading.
 */
export function EarlyCell() {
  const field = useRef<HTMLTextAreaElement>(null);
  const isFromServer = useSyncExternalStore(
    () => () => {},
    () => false,
    () => true
  );
  useLayoutEffect(() => {
    delete document.documentElement.dataset.loading;
    // The script in the page is there only when the server sent the page.
    if (!window.quadrilleEarly) {
      const tag = document.createElement('script');
      tag.textContent = script;
      document.head.appendChild(tag);
      tag.remove();
    }
    const early = window.quadrilleEarly!;
    if (early.now?.isLeft && early.now.field !== field.current) early.now.end();
    if (!early.now) delete document.documentElement.dataset.started;
    if (early.now?.field !== field.current)
      early.begin(field.current!.closest('[data-early]')!, ...SHAPE);
    const { now } = early;
    if (now) now.isLeft = false;
    return () => {
      // In development React takes a page down and puts it up again at once.
      if (now) now.isLeft = true;
      setTimeout(() => now?.isLeft && now.end());
    };
  }, []);
  return (
    <>
      <div
        data-written
        suppressHydrationWarning
        dangerouslySetInnerHTML={{ __html: '' }}
        className='frame-start frame-cells'
      />
      <div
        suppressHydrationWarning
        className='frame-start frame-cell'
        style={{ left, top }}
      >
        <textarea
          ref={field}
          aria-label='Cell A1'
          rows={1}
          autoCapitalize='off'
          autoComplete='off'
          autoCorrect='off'
          spellCheck={false}
          suppressHydrationWarning
        />
      </div>
      {isFromServer ? (
        <script
          suppressHydrationWarning
          dangerouslySetInnerHTML={{
            __html: `${script}
document.documentElement.dataset.loading='';
try{if(location.pathname==='/'&&JSON.parse(localStorage.getItem('${LAST_USED}')).id)document.documentElement.dataset.returning=''}catch(e){}
quadrilleEarly.begin(document.querySelector('[data-early]'),${SHAPE})`
          }}
        />
      ) : null}
    </>
  );
}
