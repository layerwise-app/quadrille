import { cn } from '~/lib/utils';

/** A small link; in menus it takes the look of an item. */
export function PoweredBy({ className, ...props }: { className?: string }) {
  return (
    <a
      {...props}
      href='https://layerwise.app'
      target='_blank'
      rel='noopener'
      className={cn('text-xs text-soft hover:text-ink hover:underline', className)}
    >
      Powered by Layerwise
    </a>
  );
}
