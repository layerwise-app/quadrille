import type { TeamState } from '~/files/team-workbook';
import { recent } from '~/lib/format';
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

/** Saved, Saving, or Offline, for a workbook in a workspace. */
export function TeamStatus({ state }: { state: TeamState }) {
  const { info, save, offline, canEdit } = state;
  const unsent = save !== 'saved';
  const [text, title] = offline
    ? [
        'Offline',
        unsent
          ? 'Your changes are kept in this browser and sent when you’re back online.'
          : 'You’re not connected.'
      ]
    : save === 'failed'
      ? ['Not saved', 'Your changes are kept in this browser.']
      : unsent
        ? ['Saving', 'Changes are sent a moment after you stop.']
        : [
            canEdit ? 'Saved' : 'Looking',
            `${info.updatedBy}, ${recent(info.updatedAt)}`
          ];
  return (
    <span
      role='status'
      title={title}
      className={offline || save === 'failed' ? 'text-destructive' : undefined}
    >
      {text}
    </span>
  );
}
