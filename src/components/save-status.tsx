import type { ArrivalState } from '~/files/arrivals';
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
      className={state === 'failed' ? 'text-destructive' : 'max-md:sr-only'}
    >
      {LOCAL[state]}
    </span>
  );
}

/** A workbook that's uploaded for the first time, behind the open sheet */
export const arrivalText = ({
  status,
  message
}: ArrivalState): [text: string, title: string] =>
  status === 'offline'
    ? [
        'Offline',
        'The workbook is kept in this browser and uploaded when you’re back online.'
      ]
    : status === 'failed'
      ? [
          'Not saved',
          `${message} The workbook is kept in this browser, and the upload is tried again.`
        ]
      : [
          'Saving',
          'The workbook is kept in this browser while it’s uploaded. You can go on working.'
        ];

/** Saved, Saving, or Offline, for a workbook in a workspace. */
export function TeamStatus({ state }: { state: TeamState }) {
  const { info, save, offline, canEdit, arrival } = state;
  const unsent = save !== 'saved';
  const [text, title] = arrival
    ? arrivalText(arrival)
    : offline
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
  const isBad = arrival
    ? arrival.status !== 'saving'
    : offline || save === 'failed';
  return (
    <span
      role='status'
      title={title}
      className={isBad ? 'text-destructive' : undefined}
    >
      {text}
    </span>
  );
}
