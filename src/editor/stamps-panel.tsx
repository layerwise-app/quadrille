import { useState } from 'react';
import { Button } from '~/components/ui/button';
import { Field, Input, Select } from '~/components/ui/field';
import { longDate } from '~/lib/format';
import type { Stamp } from '~/workbook/stamps';
import { rangeName } from '~/xlsx/refs';
import { Panel } from './panel';
import type { EditorSession } from './session';

export type StampActions = {
  /** Who can be asked; null when the workbook isn't in a workspace */
  approvers: { id: string; name: string }[] | null;
  /** The person using the app, when they may approve this stamp */
  canStamp: (stamp: Stamp) => boolean;
  /** Whether this person may take a stamp or a request away */
  canRemove: (stamp: Stamp) => boolean;
  canAsk: boolean;
  request: (stamp: Stamp) => Promise<void>;
  approve: (stamp: Stamp) => Promise<void>;
  remove: (stamp: Stamp) => Promise<void>;
};

const STATE = {
  valid: { label: 'Approved', look: 'text-stamp' },
  outdated: { label: 'Out of date', look: 'text-stamp-old border-dashed' },
  waiting: { label: 'Needs approval', look: 'text-soft border-dotted' }
};

export function StampsPanel({
  session,
  actions,
  me,
  version,
  onClose
}: {
  session: EditorSession;
  actions: StampActions | null;
  /** Name to suggest on a stamp */
  me: string;
  version: number;
  onClose: () => void;
}) {
  void version;
  const [name, setName] = useState(me);
  const [approver, setApprover] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const selection = session.selection();
  const stamps = session.stamps;

  const act = async (what: () => Promise<void>) => {
    setBusy(true);
    setError('');
    try {
      await what();
    } catch (cause) {
      setError(
        cause instanceof Error ? cause.message : 'That didn’t work. Try again.'
      );
    }
    setBusy(false);
  };

  return (
    <Panel title='Stamps' onClose={onClose}>
      <p className='border-b px-4 py-3 text-pretty text-soft'>
        A stamped range is locked. When something it depends on changes, the
        stamp goes out of date.
      </p>
      {stamps.length === 0 ? (
        <p className='border-b px-4 py-3 text-soft'>No range needs approval yet.</p>
      ) : (
        <ul>
          {stamps.map((stamp) => {
            const state = session.stampState(stamp.id);
            const { label, look } = STATE[state];
            const sheet = session.live.sheets[stamp.sheetId]?.name ?? '';
            return (
              <li key={stamp.id} className='border-b px-4 py-3'>
                <button
                  type='button'
                  onClick={() => session.goTo(stamp.sheetId, stamp.range)}
                  className='cursor-pointer text-left font-medium underline decoration-line-strong underline-offset-3 hover:decoration-current'
                >
                  {sheet} {rangeName(stamp.range)}
                </button>
                <div className={`stamp-mark mt-2.5 ml-0.5 px-3 py-2 ${look}`}>
                  <p className='font-semibold'>{label}</p>
                  <p>
                    {stamp.stampedAt
                      ? `${stamp.stampedBy}, ${longDate(stamp.stampedAt)}`
                      : stamp.approverName
                        ? `Asked ${stamp.approverName} on ${longDate(stamp.requestedAt)}`
                        : `Asked on ${longDate(stamp.requestedAt)}`}
                  </p>
                </div>
                {actions ? (
                  <div className='mt-3 flex flex-wrap items-end gap-2'>
                    {state !== 'valid' && actions.canStamp(stamp) ? (
                      <>
                        {actions.approvers === null ? (
                          <Input
                            aria-label='Your name on the stamp'
                            placeholder='Your name'
                            value={name}
                            maxLength={60}
                            onChange={(e) => setName(e.target.value)}
                            className='h-7 w-32'
                          />
                        ) : null}
                        <Button
                          size='sm'
                          disabled={busy || !name.trim()}
                          onClick={() =>
                            void act(() =>
                              actions.approve({
                                ...stamp,
                                stampedBy: name.trim(),
                                stampedAt: Date.now(),
                                fingerprint: session.fingerprint(
                                  stamp.sheetId,
                                  stamp.range
                                )
                              })
                            )
                          }
                        >
                          {state === 'outdated' ? 'Stamp again' : 'Stamp it'}
                        </Button>
                      </>
                    ) : null}
                    {actions.canRemove(stamp) ? (
                      <Button
                        size='sm'
                        variant='outline'
                        disabled={busy}
                        onClick={() => void act(() => actions.remove(stamp))}
                      >
                        Remove
                      </Button>
                    ) : null}
                  </div>
                ) : null}
              </li>
            );
          })}
        </ul>
      )}
      {error ? (
        <p role='alert' className='px-4 py-3 text-destructive'>
          {error}
        </p>
      ) : null}
      {actions?.canAsk ? (
        <form
          className='grid gap-3 px-4 py-4'
          onSubmit={(event) => {
            event.preventDefault();
            const at = session.selection();
            if (!at) return;
            const person = actions.approvers?.find((a) => a.id === approver);
            void act(() =>
              actions.request({
                id: crypto.randomUUID(),
                sheetId: at.sheetId,
                range: at.range,
                approverId: person?.id ?? null,
                approverName: person?.name ?? '',
                requestedBy: me,
                requestedAt: Date.now(),
                stampedBy: null,
                stampedAt: null,
                fingerprint: null
              })
            );
          }}
        >
          <h3 className='font-semibold'>Ask for approval</h3>
          <p className='text-soft'>
            Selected: <span className='text-ink'>{selection?.name ?? 'nothing'}</span>
          </p>
          {actions.approvers ? (
            <Field label='Approver' htmlFor='approver'>
              <Select
                id='approver'
                value={approver}
                onChange={(e) => setApprover(e.target.value)}
              >
                <option value=''>Anyone who can approve</option>
                {actions.approvers.map((a) => (
                  <option key={a.id} value={a.id}>
                    {a.name}
                  </option>
                ))}
              </Select>
            </Field>
          ) : null}
          <Button type='submit' variant='outline' size='sm' disabled={busy || !selection}>
            Ask for a stamp
          </Button>
        </form>
      ) : null}
    </Panel>
  );
}
