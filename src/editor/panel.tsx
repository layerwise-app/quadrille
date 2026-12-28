import { XIcon } from 'lucide-react';
import type { ReactNode } from 'react';
import { Button } from '~/components/ui/button';

/** A slip beside the sheet; on a phone it covers the lower part. */
export function Panel({
  title,
  onClose,
  children,
  footer
}: {
  title: string;
  onClose: () => void;
  children: ReactNode;
  footer?: ReactNode;
}) {
  return (
    <aside
      aria-label={title}
      onKeyDown={(event) => {
        if (event.key === 'Escape') onClose();
      }}
      className='flex min-h-0 w-[312px] shrink-0 flex-col border-l border-line-strong bg-popover text-[13px] max-md:fixed max-md:inset-x-0 max-md:bottom-0 max-md:z-[1050] max-md:h-[68dvh] max-md:w-full max-md:border-t-2 max-md:border-l-0 max-md:border-t-margin max-md:shadow-panel'
    >
      <div className='flex h-11 shrink-0 items-center gap-2 border-b pr-2 pl-4'>
        <h2 className='flex-1 font-heading text-lg'>{title}</h2>
        <Button
          variant='ghost'
          size='icon'
          onClick={onClose}
          aria-label={`Close ${title.toLowerCase()}`}
        >
          <XIcon />
        </Button>
      </div>
      <div className='min-h-0 flex-1 overflow-y-auto overscroll-contain'>
        {children}
      </div>
      {footer ? <div className='shrink-0 border-t p-3'>{footer}</div> : null}
    </aside>
  );
}
