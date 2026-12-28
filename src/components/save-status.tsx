import type { SaveState } from '~/workbook/autosave';

const LOCAL: Record<SaveState, string> = {
  saved: 'Kept in this browser',
  waiting: 'Saving in this browser',
  saving: 'Saving in this browser',
  offline: 'Not saved',
  failed: 'Not saved: this browser is out of space'
};

/** How a workbook without an account is kept. It never leaves the computer. */
export function LocalStatus({ state }: { state: SaveState }) {
  return (
    <span
      role='status'
      title='This file stays on your computer. Nothing is sent to the server.'
      className={state === 'failed' ? 'text-destructive' : undefined}
    >
      {LOCAL[state]}
    </span>
  );
}
