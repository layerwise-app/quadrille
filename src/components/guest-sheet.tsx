import { Link, useNavigate, useParams } from '@tanstack/react-router';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { EditorSession } from '~/editor/session';
import type { StampActions } from '~/editor/stamps-panel';
import { WorkbookEditor, type EditorHandle } from '~/editor/workbook-editor';
import { lastUsed, setLastUsed } from '~/files/last-used';
import { blankWorkbook } from '~/files/new-workbook';
import { takeOpened, useOpening, type OpenedWorkbook } from '~/files/opening';
import { newId } from '~/lib/ids';
import { config } from '~/quadrille.config';
import { createAutosave, type SaveState } from '~/workbook/autosave';
import { FilesMenu } from './files-menu';
import { LocalStatus } from './save-status';
import { MissingWorkbook } from './sheet-states';
import { Button } from './ui/button';

// The largest part of the app, so it starts to load before anything else is
// known. It never goes into the server's code.
if (!import.meta.env.SSR) void import('~/editor/session').catch(() => {});

export type Who = 'guest' | 'member' | 'unknown';

type Shown = {
  /** 1 editor; it stays while a workbook gets its own address */
  key: string;
  /** Null for an empty workbook that has no address yet */
  id: string | null;
  isMoving: boolean;
};

/**
 * The spreadsheet for people without an account, at / and /sheet/…. The route
 * above both addresses shows it, so going from 1 to the other keeps the
 * editor as it is.
 */
export function GuestSheet({ who }: { who: Who }) {
  const { id: address } = useParams({ strict: false }) as { id?: string };
  const navigate = useNavigate();
  const id = !address || address === 'new' ? null : address;
  const [shown, setShown] = useState<Shown>(() => ({
    key: newId(),
    id,
    isMoving: false
  }));
  if (shown.id === id) {
    if (shown.isMoving) setShown({ ...shown, isMoving: false });
  } else if (!shown.isMoving || id !== null)
    setShown({ key: newId(), id, isMoving: false });

  const onAddress = useCallback(
    (next: string) => {
      setShown((now) => ({ ...now, id: next, isMoving: true }));
      void navigate({
        to: '/sheet/$id',
        params: { id: next },
        replace: true,
        resetScroll: false
      });
    },
    [navigate]
  );

  return (
    <GuestWorkbook
      key={shown.key}
      id={shown.id}
      ownId={shown.key}
      isFront={!address}
      who={who}
      onAddress={onAddress}
    />
  );
}

/** The workbook this browser used last, if it's still there */
async function findLast(): Promise<{ id: string; workbook: OpenedWorkbook } | null> {
  const [{ listLocal }, last] = [await import('~/files/local-store'), lastUsed()];
  // Browsers from before this was kept track of have a newest workbook.
  const id = last ? last.id : (await listLocal())[0]?.id;
  const workbook = id ? await read(id) : null;
  return workbook && { id: id!, workbook };
}

async function read(id: string): Promise<OpenedWorkbook | null> {
  const { loadLocal } = await import('~/files/local-store');
  const found = await loadLocal(id);
  return found && { name: found.name, doc: found.doc, original: found.original };
}

function GuestWorkbook({
  id: givenId,
  ownId,
  isFront,
  who,
  onAddress
}: {
  id: string | null;
  /** The ID an empty workbook gets with its first change */
  ownId: string;
  isFront: boolean;
  who: Who;
  onAddress: (id: string) => void;
}) {
  const [workbook, setWorkbook] = useState<OpenedWorkbook | null>(
    () => (givenId && takeOpened(givenId)) || null
  );
  const [isMissing, setMissing] = useState(false);
  /** Empty and never touched: not saved, and with the start hint */
  const [isBlank, setBlank] = useState(givenId === null);
  const [state, setState] = useState<SaveState>('saved');
  const editor = useRef<EditorHandle>(null);
  const id = useRef(givenId);
  const name = useRef(workbook?.name ?? '');
  const navigate = useNavigate();
  const { openFile, openSample } = useOpening();

  // The address may change later; this is about the first one.
  const start = useRef({ isFront, workbook }).current;
  useEffect(() => {
    let gone = false;
    const show = (found: OpenedWorkbook) => {
      name.current = found.name;
      setWorkbook(found);
    };
    const showBlank = () => {
      delete document.documentElement.dataset.returning;
      show(blankWorkbook());
    };
    const open = async () => {
      if (!start.isFront) delete document.documentElement.dataset.returning;
      if (start.workbook) return;
      if (id.current) {
        const found = await read(id.current).catch(() => null);
        if (gone) return;
        if (found) show(found);
        else setMissing(true);
        return;
      }
      // A file that was chosen while the page loaded comes before both.
      const early = window.quadrilleEarly?.now;
      const file = early?.file;
      const sample = early?.sample;
      if (file) openFile(file);
      else if (sample) openSample(sample);
      const last =
        start.isFront && !file && !sample ? await findLast().catch(() => null) : null;
      if (gone) return;
      if (!last) return showBlank();
      id.current = last.id;
      setBlank(false);
      show(last.workbook);
      delete document.documentElement.dataset.returning;
      onAddress(last.id);
    };
    void open();
    return () => {
      gone = true;
    };
  }, [start, onAddress, openFile, openSample]);

  const autosave = useMemo(
    () =>
      createAutosave({
        idle: config.saving.idleSeconds * 1000,
        atMost: config.saving.atMostEverySeconds * 1000,
        onState: setState,
        save: async () => {
          const doc = editor.current?.doc();
          if (!doc || !id.current) return 'saved';
          const { saveLocal } = await import('~/files/local-store');
          await saveLocal(id.current, name.current, doc);
          return 'saved';
        }
      }),
    []
  );

  /** Remembers the place in this workbook for the next visit. */
  const remember = useCallback((isInUse: boolean) => {
    const session = editor.current?.session;
    if (!id.current || !session?.isRendered) return;
    // A tab that's only being closed doesn't take over from the one in use.
    if (isInUse || lastUsed()?.id === id.current)
      setLastUsed({ id: id.current, view: session.view() });
  }, []);

  const changed = useCallback(() => {
    autosave.touch();
    if (id.current) {
      if (lastUsed()?.id !== id.current) remember(true);
      return;
    }
    // The first change makes it a workbook of its own.
    id.current = ownId;
    setLastUsed({ id: ownId });
    setBlank(false);
    onAddress(ownId);
    // The editor is still in the middle of the change.
    setTimeout(() => void autosave.flush());
  }, [autosave, onAddress, ownId, remember]);

  const isOpen = useRef(false);
  useEffect(() => {
    isOpen.current = true;
    const onVisible = () => {
      const isHidden = document.visibilityState === 'hidden';
      if (isHidden) void autosave.flush();
      remember(!isHidden);
    };
    const onLeave = () => remember(false);
    const warn = (event: BeforeUnloadEvent) => {
      if (autosave.isDirty()) {
        void autosave.flush();
        event.preventDefault();
      }
    };
    document.addEventListener('visibilitychange', onVisible);
    window.addEventListener('pagehide', onLeave);
    window.addEventListener('beforeunload', warn);
    return () => {
      document.removeEventListener('visibilitychange', onVisible);
      window.removeEventListener('pagehide', onLeave);
      window.removeEventListener('beforeunload', warn);
      isOpen.current = false;
      remember(false);
      // In development React closes a page and opens it again at once.
      void autosave.flush().then(() => {
        if (!isOpen.current) autosave.stop();
      });
    };
  }, [autosave, remember]);

  // Kept until the page goes on; opening a workbook makes it the last one.
  const view = useMemo(() => {
    const last = workbook && !isBlank ? lastUsed() : null;
    return last?.id === id.current ? last?.view : null;
    // The place counts when the workbook opens, not later.
  }, [workbook]);
  useEffect(() => {
    if (workbook && id.current) setLastUsed({ id: id.current, view });
  }, [workbook, view]);

  const stampActions = useCallback(
    (session: EditorSession): StampActions => ({
      approvers: null,
      canStamp: () => true,
      canRemove: () => true,
      canAsk: true,
      request: async (stamp) => {
        session.editStamps([...session.stamps, stamp]);
        changed();
      },
      approve: async (stamp) => {
        session.editStamps(
          session.stamps.map((s) => (s.id === stamp.id ? stamp : s))
        );
        changed();
      },
      remove: async (stamp) => {
        session.editStamps(session.stamps.filter((s) => s.id !== stamp.id));
        changed();
      }
    }),
    [changed]
  );

  if (isMissing)
    return (
      <MissingWorkbook
        title='This workbook isn’t in this browser'
        message='Workbooks opened without an account stay on the computer where they were opened. It may be on another one, or it was removed.'
        action='Start with an empty workbook'
        onHome={() =>
          void navigate({ to: '/sheet/$id', params: { id: 'new' }, replace: true })
        }
      />
    );
  return (
    <WorkbookEditor
      ref={(handle) => {
        // Kept while the page closes, for the last save.
        if (handle) editor.current = handle;
      }}
      workbook={workbook}
      files={<FilesMenu who={who} />}
      isBlank={isBlank}
      canSignIn={who === 'guest'}
      early
      view={view}
      readOnly={false}
      status={isBlank || !workbook ? null : <LocalStatus state={state} />}
      onChange={changed}
      onEditing={() => setBlank(false)}
      onSaveNow={() => void autosave.flush()}
      onName={(next) => {
        name.current = next;
        setWorkbook((now) => now && Object.assign(now, { name: next }));
        changed();
      }}
      stampActions={stampActions}
      actions={who === 'guest' ? <AccountLinks /> : null}
    />
  );
}

function AccountLinks() {
  if (!config.features.accounts) return null;
  return (
    <>
      <Button asChild variant='ghost' size='sm' className='max-md:h-10'>
        <Link to='/sign-in'>Sign in</Link>
      </Button>
      <Button asChild variant='ghost' size='sm' className='max-md:hidden'>
        <Link to='/sign-up'>Create an account</Link>
      </Button>
    </>
  );
}
