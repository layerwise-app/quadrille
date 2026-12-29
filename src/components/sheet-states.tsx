import type { ReactNode } from 'react';
import { Button } from '~/components/ui/button';
import { Logo } from './logo';
import { SheetFrame } from './sheet-frame';

function Frame({
  tools,
  isOff,
  children
}: {
  tools?: boolean;
  isOff?: boolean;
  children?: ReactNode;
}) {
  return (
    <div className='flex h-dvh flex-col bg-paper'>
      <div className='flex h-11 shrink-0 items-center border-b'>
        <span className='flex w-[46px] justify-center'>
          <Logo className='size-6' />
        </span>
        <span className='h-full w-[1.5px] bg-margin' />
      </div>
      <div className='relative min-h-0 flex-1'>
        <SheetFrame tools={tools} isOff={isOff} />
        {children}
      </div>
      <div className='h-12 shrink-0 border-t md:hidden' />
    </div>
  );
}

export function LoadingSheet({ tools }: { tools?: boolean }) {
  return (
    <Frame tools={tools}>
      <p role='status' className='sr-only'>
        Loading the workbook
      </p>
    </Frame>
  );
}

export function MissingWorkbook({
  title,
  message,
  onHome,
  action
}: {
  title: string;
  message: string;
  onHome: () => void;
  action: string;
}) {
  return (
    <Frame isOff>
      <div className='absolute top-1/4 left-1/2 w-[calc(100%-2rem)] max-w-md -translate-x-1/2 rounded-[3px] border border-t-2 border-line-strong border-t-margin bg-popover p-5 shadow-panel'>
        <h1 className='font-heading text-2xl text-balance'>{title}</h1>
        <p className='mt-2 text-sm text-pretty text-soft'>{message}</p>
        <Button className='mt-5' onClick={onHome}>
          {action}
        </Button>
      </div>
    </Frame>
  );
}
