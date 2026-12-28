import { useQuery, useQueryClient } from '@tanstack/react-query';
import { useState } from 'react';
import { toast } from 'sonner';
import { longDate } from '~/lib/format';
import { config } from '~/quadrille.config';
import {
  makeLink,
  readLink,
  removeLink,
  setLinkDownload
} from '~/server/functions';
import { Button } from './ui/button';
import { Dialog } from './ui/dialog';
import { Input } from './ui/field';

/** A link that lets anybody who has it look at the workbook. */
export function ShareDialog({
  id,
  onClose
}: {
  id: string;
  onClose: () => void;
}) {
  const queries = useQueryClient();
  const key = ['link', id];
  const link = useQuery({
    queryKey: key,
    queryFn: () => readLink({ data: { id } }),
    staleTime: 0
  });
  const [busy, setBusy] = useState(false);
  const act = async (what: () => Promise<unknown>, done: string) => {
    setBusy(true);
    try {
      await what();
      await queries.invalidateQueries({ queryKey: key });
      toast(done);
    } catch (error) {
      toast(error instanceof Error ? error.message : 'That didn’t work.');
    }
    setBusy(false);
  };
  const url = link.data ? `${window.location.origin}/s/${link.data.token}` : '';
  return (
    <Dialog
      open
      onOpenChange={(open) => !open && onClose()}
      title='Share a link'
      description='Anybody with the link can look at this workbook and every sheet in it, without an account. Nobody can change it through the link.'
    >
      {link.isPending ? (
        <p role='status' className='h-24 text-sm text-soft'>
          Looking for a link
        </p>
      ) : link.isError ? (
        <p role='alert' className='text-sm text-destructive'>
          The link didn’t load. Close this and try again.
        </p>
      ) : link.data ? (
        <div className='grid gap-4 text-sm'>
          <div className='flex gap-2'>
            <Input
              readOnly
              aria-label='Link to this workbook'
              value={url}
              onFocus={(e) => e.target.select()}
            />
            <Button
              onClick={() =>
                void navigator.clipboard
                  .writeText(url)
                  .then(() => toast('The link is copied.'))
              }
            >
              Copy
            </Button>
          </div>
          <label className='flex cursor-pointer items-center gap-2'>
            <input
              type='checkbox'
              className='size-4 accent-(--pen)'
              checked={link.data.canDownload}
              disabled={busy}
              onChange={(e) => {
                const canDownload = e.target.checked;
                void act(
                  () => setLinkDownload({ data: { id, canDownload } }),
                  canDownload ? 'Downloads are on.' : 'Downloads are off.'
                );
              }}
            />
            Allow downloads as .xlsx and .csv
          </label>
          <p className='text-[13px] text-soft'>
            Made by {link.data.createdBy} on {longDate(new Date(link.data.createdAt))}.
          </p>
          <div className='flex flex-wrap gap-2 border-t pt-4'>
            <Button
              variant='outline'
              size='sm'
              disabled={busy}
              onClick={() =>
                void act(
                  () =>
                    makeLink({
                      data: { id, canDownload: link.data!.canDownload }
                    }),
                  'The earlier link doesn’t work any more.'
                )
              }
            >
              Replace the link
            </Button>
            <Button
              variant='danger'
              size='sm'
              disabled={busy}
              onClick={() =>
                void act(() => removeLink({ data: { id } }), 'The link is off.')
              }
            >
              Turn it off
            </Button>
          </div>
        </div>
      ) : (
        <Button
          disabled={busy}
          onClick={() =>
            void act(
              () => makeLink({ data: { id, canDownload: false } }),
              `The link is on. Only people you give it to can find it, not search engines or ${config.name}’s other users.`
            )
          }
        >
          Make a link
        </Button>
      )}
    </Dialog>
  );
}
