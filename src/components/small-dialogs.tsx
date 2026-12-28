import { useState } from 'react';
import { Button } from './ui/button';
import { Dialog, DialogActions } from './ui/dialog';
import { Field, Input } from './ui/field';

/** Asks for 1 name. */
export function NameDialog({
  title,
  description,
  name: before,
  action,
  onName,
  onClose
}: {
  title: string;
  description?: string;
  name: string;
  action: string;
  onName: (name: string) => Promise<unknown>;
  onClose: () => void;
}) {
  const [name, setName] = useState(before);
  const [busy, setBusy] = useState(false);
  return (
    <Dialog
      open
      onOpenChange={(open) => !open && onClose()}
      title={title}
      description={description}
    >
      <form
        onSubmit={async (event) => {
          event.preventDefault();
          setBusy(true);
          await onName(name.trim());
          onClose();
        }}
      >
        <Field label='Name' htmlFor='dialog-name'>
          <Input
            id='dialog-name'
            autoFocus
            required
            maxLength={120}
            value={name}
            onFocus={(e) => e.target.select()}
            onChange={(e) => setName(e.target.value)}
          />
        </Field>
        <DialogActions>
          <Button variant='outline' onClick={onClose}>
            Cancel
          </Button>
          <Button type='submit' disabled={busy || !name.trim()}>
            {action}
          </Button>
        </DialogActions>
      </form>
    </Dialog>
  );
}

/** Most keyboards type ' where the name has ’ */
const plain = (text: string) => text.trim().replace(/[‘’]/g, "'");

/** Asks before something that can't be undone. */
export function SureDialog({
  title,
  message,
  action,
  typed,
  onSure,
  onClose
}: {
  title: string;
  message: string;
  action: string;
  /** Text to type first, for the largest deletions */
  typed?: string;
  onSure: () => Promise<unknown>;
  onClose: () => void;
}) {
  const [busy, setBusy] = useState(false);
  const [text, setText] = useState('');
  return (
    <Dialog
      open
      onOpenChange={(open) => !open && onClose()}
      title={title}
      description={message}
    >
      {typed ? (
        <Field label={`Type “${typed}” to go on`} htmlFor='dialog-sure'>
          <Input
            id='dialog-sure'
            autoFocus
            autoComplete='off'
            value={text}
            onChange={(e) => setText(e.target.value)}
          />
        </Field>
      ) : null}
      <DialogActions>
        <Button variant='outline' onClick={onClose}>
          Cancel
        </Button>
        <Button
          variant='danger'
          disabled={busy || (typed !== undefined && plain(text) !== plain(typed))}
          onClick={async () => {
            setBusy(true);
            await onSure();
            onClose();
          }}
        >
          {action}
        </Button>
      </DialogActions>
    </Dialog>
  );
}
