import type { ComponentProps, ReactNode } from 'react';
import { cn } from '~/lib/utils';

export const inputClass =
  'h-9 w-full min-w-0 rounded-[3px] border border-[var(--input)] bg-[var(--popover)] px-2.5 text-base text-[var(--ink)] placeholder:text-[var(--ink-soft)] focus-visible:border-[var(--pen)] focus-visible:outline-2 focus-visible:outline-offset-0 focus-visible:outline-[var(--pen)] disabled:bg-[var(--desk)] disabled:text-[var(--ink-soft)] aria-invalid:border-[var(--destructive)] sm:text-sm';

export function Input({ className, ...props }: ComponentProps<'input'>) {
  return <input className={cn(inputClass, className)} {...props} />;
}

export function Select({ className, ...props }: ComponentProps<'select'>) {
  return (
    <select className={cn(inputClass, 'cursor-pointer pr-7', className)} {...props} />
  );
}

/** A label, its control, and what to know about it. */
export function Field({
  label,
  hint,
  error,
  htmlFor,
  children
}: {
  label: string;
  hint?: ReactNode;
  error?: string | null;
  htmlFor: string;
  children: ReactNode;
}) {
  return (
    <div className='grid gap-1.5'>
      <label htmlFor={htmlFor} className='text-sm font-medium'>
        {label}
      </label>
      {children}
      {error ? (
        <p
          id={`${htmlFor}-note`}
          role='alert'
          className='text-[13px] text-[var(--destructive)]'
        >
          {error}
        </p>
      ) : hint ? (
        <p id={`${htmlFor}-note`} className='text-[13px] text-[var(--ink-soft)]'>
          {hint}
        </p>
      ) : null}
    </div>
  );
}
