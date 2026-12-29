import { Dialog } from '~/components/ui/dialog';

const GROUPS: [string, [string, string][]][] = [
  [
    'Move and select',
    [
      ['Arrow keys', 'Move 1 cell'],
      ['Mod+Arrow', 'Jump to the edge of the data'],
      ['Shift+Arrow', 'Extend the selection'],
      ['Tab, Shift+Tab', 'Next or previous cell'],
      ['Mod+A', 'Select everything'],
      ['Page Down, Page Up', 'Move 1 screen']
    ]
  ],
  [
    'Edit',
    [
      ['Enter or F2', 'Edit the cell'],
      ['Escape', 'Stop without changing it'],
      ['Alt+Enter', 'New line in a cell'],
      ['Delete', 'Clear the cells'],
      ['Mod+Z', 'Undo'],
      ['Mod+Shift+Z', 'Redo'],
      ['Mod+C, X, V', 'Copy, cut, paste'],
      ['Mod+D, Mod+R', 'Fill down or right']
    ]
  ],
  [
    'Look',
    [
      ['Mod+B, I, U', 'Bold, italic, underline'],
      ['Mod+Shift+X', 'Strikethrough']
    ]
  ],
  [
    'Workbook',
    [
      ['Mod+O', 'Open a file'],
      ['Mod+F', 'Find and replace'],
      ['Mod+S', 'Save now'],
      ['Mod+P', 'Print or save as PDF'],
      ['Mod+/', 'This list']
    ]
  ]
];

export function Shortcuts({
  open,
  onOpenChange
}: {
  open: boolean;
  onOpenChange: (open: boolean) => void;
}) {
  const mod =
    typeof navigator !== 'undefined' && /Mac|iPhone|iPad/.test(navigator.userAgent)
      ? 'Cmd'
      : 'Ctrl';
  return (
    <Dialog open={open} onOpenChange={onOpenChange} title='Keyboard shortcuts' wide>
      <div className='gap-x-10 sm:columns-2'>
        {GROUPS.map(([title, keys]) => (
          <section key={title} className='mb-5 break-inside-avoid'>
            <h3 className='border-b pb-1 text-[13px] font-semibold'>{title}</h3>
            <dl>
              {keys.map(([key, what]) => (
                <div
                  key={key}
                  className='flex justify-between gap-4 border-b py-1.5 text-[13px]'
                >
                  <dt>{what}</dt>
                  <dd className='text-right text-soft'>
                    {key.replaceAll('Mod', mod)}
                  </dd>
                </div>
              ))}
            </dl>
          </section>
        ))}
      </div>
    </Dialog>
  );
}
