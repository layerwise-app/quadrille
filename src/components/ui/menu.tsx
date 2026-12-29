import { CheckIcon } from 'lucide-react';
import { DropdownMenu as Primitive } from 'radix-ui';
import type { ComponentProps, ReactNode } from 'react';
import { cn } from '~/lib/utils';

export const Menu = Primitive.Root;
export const MenuTrigger = Primitive.Trigger;

export function MenuContent({
  className,
  ...props
}: ComponentProps<typeof Primitive.Content>) {
  return (
    <Primitive.Portal>
      <Primitive.Content
        align='start'
        sideOffset={4}
        collisionPadding={8}
        className={cn(
          'z-[1090] max-h-(--radix-dropdown-menu-content-available-height) min-w-52 overflow-y-auto rounded-[3px] border border-[var(--line-strong)] bg-[var(--popover)] py-1 text-[13px] text-[var(--ink)] shadow-[var(--shadow-panel)]',
          className
        )}
        {...props}
      />
    </Primitive.Portal>
  );
}

const item =
  'flex min-h-8 max-md:min-h-10 cursor-pointer items-center gap-3 px-3 py-1.5 outline-none select-none data-disabled:cursor-default data-disabled:text-[var(--ink-soft)] data-highlighted:bg-[var(--pen-wash)]';

export function MenuItem({
  className,
  shortcut,
  danger,
  children,
  ...props
}: ComponentProps<typeof Primitive.Item> & {
  shortcut?: string;
  danger?: boolean;
}) {
  return (
    <Primitive.Item
      className={cn(item, danger && 'text-[var(--destructive)]', className)}
      {...props}
    >
      {props.asChild ? (
        children
      ) : (
        <>
          <span className='flex-1'>{children}</span>
          {shortcut ? (
            <span className='text-xs text-[var(--ink-soft)] max-md:hidden'>
              {shortcut}
            </span>
          ) : null}
        </>
      )}
    </Primitive.Item>
  );
}

export function MenuCheck({
  children,
  ...props
}: ComponentProps<typeof Primitive.CheckboxItem>) {
  return (
    <Primitive.CheckboxItem className={item} {...props}>
      <span className='flex-1'>{children}</span>
      <Primitive.ItemIndicator>
        <CheckIcon className='size-3.5' />
      </Primitive.ItemIndicator>
    </Primitive.CheckboxItem>
  );
}

export const MenuLine = () => (
  <Primitive.Separator className='my-1 h-px bg-[var(--line)]' />
);

export function MenuLabel({ children }: { children: ReactNode }) {
  return (
    <Primitive.Label className='px-3 pt-1.5 pb-1 text-xs text-[var(--ink-soft)]'>
      {children}
    </Primitive.Label>
  );
}
