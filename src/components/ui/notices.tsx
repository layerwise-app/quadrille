import { useTheme } from 'next-themes';
import { Toaster } from 'sonner';

/** Short messages at the bottom of the screen. */
export function Notices() {
  const { resolvedTheme } = useTheme();
  return (
    <Toaster
      theme={resolvedTheme === 'dark' ? 'dark' : 'light'}
      position='bottom-center'
      offset={48}
      icons={{ success: null, error: null, info: null, warning: null }}
      toastOptions={{
        unstyled: true,
        classNames: {
          toast:
            'flex w-full items-center gap-3 rounded-[3px] border-l-2 border-l-[var(--margin)] bg-[var(--primary)] px-3.5 py-2.5 text-[13px] leading-5 text-[var(--primary-foreground)] shadow-[var(--shadow-panel)] font-sans',
          content: 'flex-1 text-pretty',
          actionButton:
            'shrink-0 cursor-pointer font-semibold underline underline-offset-3'
        }
      }}
    />
  );
}
