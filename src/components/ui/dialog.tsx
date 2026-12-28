import { XIcon } from 'lucide-react';
import { Dialog as Primitive } from 'radix-ui';
import type { ReactNode } from 'react';
import { cn } from '~/lib/utils';
import { Button } from './button';

/**
 * A sheet of paper over the desk: centered on wide screens, from the bottom
 * edge on phones.
 */
export function Dialog({
  open,
  onOpenChange,
  title,
  description,
  wide,
  children
}: {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  title: string;
  description?: ReactNode;
  wide?: boolean;
  children?: ReactNode;
}) {
  return (
    <Primitive.Root open={open} onOpenChange={onOpenChange}>
      <Primitive.Portal>
        <Primitive.Overlay className='fixed inset-0 z-[1100] bg-[rgb(14_17_32/0.38)] dark:bg-[rgb(0_0_0/0.6)]' />
        <Primitive.Content
          {...(description ? {} : { 'aria-describedby': undefined })}
          className={cn(
            'fixed inset-x-0 bottom-0 z-[1101] flex max-h-[88dvh] flex-col border-t-2 border-t-[var(--margin)] bg-[var(--popover)] text-[var(--ink)] shadow-[var(--shadow-panel)] focus:outline-none sm:inset-x-auto sm:top-1/2 sm:bottom-auto sm:left-1/2 sm:max-h-[84dvh] sm:w-[calc(100%-2rem)] sm:-translate-x-1/2 sm:-translate-y-1/2 sm:rounded-[3px]',
            wide ? 'sm:max-w-3xl' : 'sm:max-w-md'
          )}
        >
          <div className='flex items-start gap-3 px-5 pt-4 pb-3'>
            <div className='min-w-0 flex-1'>
              <Primitive.Title className='font-heading text-xl leading-7'>
                {title}
              </Primitive.Title>
              {description ? (
                <Primitive.Description className='mt-1 text-sm text-pretty text-[var(--ink-soft)]'>
                  {description}
                </Primitive.Description>
              ) : null}
            </div>
            <Primitive.Close asChild>
              <Button variant='ghost' size='icon' aria-label='Close'>
                <XIcon />
              </Button>
            </Primitive.Close>
          </div>
          {children ? (
            <div className='min-h-0 flex-1 overflow-y-auto px-5 pt-1 pb-5'>
              {children}
            </div>
          ) : null}
        </Primitive.Content>
      </Primitive.Portal>
    </Primitive.Root>
  );
}

export function DialogActions({ children }: { children: ReactNode }) {
  return (
    <div className='mt-5 flex flex-col-reverse gap-2 sm:flex-row sm:justify-end'>
      {children}
    </div>
  );
}
