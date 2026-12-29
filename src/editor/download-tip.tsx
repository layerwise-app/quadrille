import { useCallback, useEffect, useRef, useState } from 'react';
import { cn } from '~/lib/utils';

const SEEN = 'quadrille-download-tip';
const SHOWN_MS = 7000;

/** Shown 1 time in this browser, after the first edit in an opened file. */
export function useDownloadTip(isOpenedFile: boolean) {
  const [isOpen, setOpen] = useState(false);
  const wasSeen = useRef(false);

  const show = useCallback(() => {
    if (!isOpenedFile || wasSeen.current) return;
    wasSeen.current = true;
    try {
      if (localStorage.getItem(SEEN)) return;
      localStorage.setItem(SEEN, '1');
    } catch {
      // Without storage it shows once on each page.
    }
    setOpen(true);
  }, [isOpenedFile]);

  useEffect(() => {
    if (!isOpen) return;
    const close = () => setOpen(false);
    const timer = setTimeout(close, SHOWN_MS);
    window.addEventListener('pointerdown', close, true);
    return () => {
      clearTimeout(timer);
      window.removeEventListener('pointerdown', close, true);
    };
  }, [isOpen]);

  return { isOpen, show };
}

export function DownloadTip({ className }: { className: string }) {
  return (
    <p
      role='status'
      className={cn(
        'pointer-events-none absolute z-[1080] w-60 rounded-[3px] bg-primary px-3 py-2 text-[13px] text-pretty text-primary-foreground shadow-panel',
        className
      )}
    >
      Only your changes are written into the file. The rest stays as it was.
    </p>
  );
}
