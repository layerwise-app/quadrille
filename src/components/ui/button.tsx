import { cva, type VariantProps } from 'class-variance-authority';
import { Slot } from 'radix-ui';
import type { ComponentProps } from 'react';
import { cn } from '~/lib/utils';

export const buttonVariants = cva(
  'inline-flex shrink-0 cursor-pointer items-center justify-center gap-1.5 rounded-[3px] border border-transparent font-medium whitespace-nowrap select-none focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[var(--pen)] aria-disabled:cursor-default disabled:cursor-default disabled:border-[var(--line)] disabled:bg-[var(--desk)] disabled:text-[var(--ink-soft)] [&_svg]:size-4 [&_svg]:shrink-0',
  {
    variants: {
      variant: {
        default:
          'bg-primary text-primary-foreground hover:bg-[var(--pen)] active:bg-primary dark:hover:bg-[var(--ink)]',
        outline:
          'border-[var(--input)] bg-[var(--paper)] text-[var(--ink)] hover:bg-[var(--pen-wash)] active:bg-[var(--line)] aria-expanded:bg-[var(--pen-wash)]',
        ghost:
          'text-[var(--ink)] hover:bg-[var(--pen-wash)] active:bg-[var(--line)] aria-expanded:bg-[var(--pen-wash)] aria-pressed:bg-[var(--pen-wash)] disabled:border-transparent disabled:bg-transparent',
        danger:
          'border-[var(--destructive)] bg-[var(--paper)] text-[var(--destructive)] hover:bg-[var(--destructive)] hover:text-[var(--paper)]',
        link: 'px-0! text-[var(--pen)] underline decoration-[var(--line-strong)] underline-offset-3 hover:decoration-current'
      },
      size: {
        sm: 'h-7 px-2.5 text-[13px]',
        default: 'h-9 px-3.5 text-sm',
        lg: 'h-11 px-5 text-[15px]',
        icon: 'size-7 text-[13px]'
      }
    },
    defaultVariants: { variant: 'default', size: 'default' }
  }
);

export function Button({
  className,
  variant,
  size,
  asChild = false,
  ...props
}: ComponentProps<'button'> &
  VariantProps<typeof buttonVariants> & { asChild?: boolean }) {
  const Comp = asChild ? Slot.Root : 'button';
  return (
    <Comp
      {...(asChild ? {} : { type: 'button' as const })}
      className={cn(buttonVariants({ variant, size }), className)}
      {...props}
    />
  );
}
