import { Link } from '@tanstack/react-router';
import type { ReactNode } from 'react';
import { config } from '~/quadrille.config';
import { Logo } from './logo';
import { PaperGrid, type GridShape } from './paper-grid';
import { PoweredBy } from './powered-by';

/** The page's own paper: 5 mm squares with the margin where the form starts. */
const PAPER: GridShape = {
  left: 46,
  top: 0,
  widths: [],
  defaultWidth: 20,
  rowHeight: 20
};

/** Sign-in and its relatives: 1 form on a sheet of quadrille paper. */
export function AccountPage({
  title,
  intro,
  children
}: {
  title: string;
  intro?: ReactNode;
  children: ReactNode;
}) {
  return (
    <div className='relative flex min-h-dvh flex-col'>
      <PaperGrid
        shape={PAPER}
        headers={false}
        className='absolute inset-0 h-full w-full'
      />
      <header className='relative flex h-11 items-center'>
        <Link
          to='/'
          aria-label={`Open ${config.name}`}
          className='flex h-full w-[46px] items-center justify-center focus-visible:outline-offset-[-2px]'
        >
          <Logo className='size-6' />
        </Link>
      </header>
      <main className='relative flex-1 pt-[9vh] pr-4 pb-12 pl-[62px] sm:pl-[106px]'>
        <div className='w-full max-w-[380px] border border-line-strong bg-paper p-5 sm:p-7'>
          <h1 className='font-heading text-3xl text-balance'>{title}</h1>
          {intro ? (
            <p className='mt-2 text-sm text-pretty text-soft'>{intro}</p>
          ) : null}
          <div className='mt-6'>{children}</div>
        </div>
      </main>
      <footer className='relative pb-6 pl-[62px] sm:pl-[106px]'>
        <PoweredBy className='bg-paper px-1' />
      </footer>
    </div>
  );
}

export function FormError({ children }: { children: ReactNode }) {
  return children ? (
    <p role='alert' className='text-sm text-pretty text-destructive'>
      {children}
    </p>
  ) : null;
}
