import { createFileRoute, useNavigate } from '@tanstack/react-router';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { LoadingSheet, MissingWorkbook } from '~/components/sheet-states';
import { LocalStatus } from '~/components/save-status';
import type { StampActions } from '~/editor/stamps-panel';
import type { EditorSession } from '~/editor/session';
import { WorkbookEditor, type EditorHandle } from '~/editor/workbook-editor';
import { useNewWorkbook } from '~/files/new-workbook';
import { takeOpened, type OpenedWorkbook } from '~/files/opening';
import { config } from '~/quadrille.config';
import { seo } from '~/utils/seo';
import { createAutosave, type SaveState } from '~/workbook/autosave';

export const Route = createFileRoute('/sheet/$id')({
  ssr: false,
  head: () => seo({ title: `Workbook — ${config.name}`, noindex: true }),
  pendingComponent: LoadingSheet,
  component: LocalWorkbookPage
});

function LocalWorkbookPage() {
  const { id } = Route.useParams();
  // Another workbook gets another editor.
  return <LocalWorkbook key={id} id={id} />;
}

function LocalWorkbook({ id }: { id: string }) {
  const [workbook, setWorkbook] = useState<OpenedWorkbook | null | undefined>(
    () => takeOpened(id)
  );
  const [state, setState] = useState<SaveState>('saved');
  const editor = useRef<EditorHandle>(null);
  const name = useRef(workbook?.name ?? '');
  const navigate = useNavigate();
  const onNew = useNewWorkbook();

  useEffect(() => {
    if (workbook !== undefined) return;
    let gone = false;
    void import('~/files/local-store')
      .then(({ loadLocal }) => loadLocal(id))
      .then((found) => {
        if (gone) return;
        name.current = found?.name ?? '';
        setWorkbook(
          found
            ? { name: found.name, doc: found.doc, original: found.original }
            : null
        );
      })
      .catch(() => !gone && setWorkbook(null));
    return () => {
      gone = true;
    };
  }, [id, workbook]);

  const autosave = useMemo(
    () =>
      createAutosave({
        idle: config.saving.idleSeconds * 1000,
        atMost: config.saving.atMostEverySeconds * 1000,
        onState: setState,
        save: async () => {
          const doc = editor.current?.doc();
          if (!doc) return 'saved';
          const { saveLocal } = await import('~/files/local-store');
          await saveLocal(id, name.current, doc);
          return 'saved';
        }
      }),
    [id]
  );

  const isOpen = useRef(false);
  useEffect(() => {
    isOpen.current = true;
    const flush = () => {
      if (document.visibilityState === 'hidden') void autosave.flush();
    };
    const warn = (event: BeforeUnloadEvent) => {
      if (autosave.isDirty()) {
        void autosave.flush();
        event.preventDefault();
      }
    };
    document.addEventListener('visibilitychange', flush);
    window.addEventListener('beforeunload', warn);
    return () => {
      document.removeEventListener('visibilitychange', flush);
      window.removeEventListener('beforeunload', warn);
      isOpen.current = false;
      // In development React closes a page and opens it again at once.
      void autosave.flush().then(() => {
        if (!isOpen.current) autosave.stop();
      });
    };
  }, [autosave]);

  const stampActions = useCallback(
    (session: EditorSession): StampActions => ({
      approvers: null,
      canStamp: () => true,
      canRemove: () => true,
      canAsk: true,
      request: async (stamp) => {
        session.editStamps([...session.stamps, stamp]);
        autosave.touch();
      },
      approve: async (stamp) => {
        session.editStamps(
          session.stamps.map((s) => (s.id === stamp.id ? stamp : s))
        );
        autosave.touch();
      },
      remove: async (stamp) => {
        session.editStamps(session.stamps.filter((s) => s.id !== stamp.id));
        autosave.touch();
      }
    }),
    [autosave]
  );

  if (workbook === undefined) return <LoadingSheet />;
  if (workbook === null)
    return (
      <MissingWorkbook
        title='This workbook isn’t in this browser'
        message='Workbooks opened without an account stay on the computer where they were opened. It may be on another one, or it was removed.'
        onHome={() => void navigate({ to: '/' })}
      />
    );
  return (
    <WorkbookEditor
      ref={(handle) => {
        // Kept while the page closes, for the last save.
        if (handle) editor.current = handle;
      }}
      workbook={workbook}
      home='/'
      readOnly={false}
      status={<LocalStatus state={state} />}
      onChange={autosave.touch}
      onSaveNow={() => void autosave.flush()}
      onName={(next) => {
        name.current = next;
        setWorkbook((now) => now && Object.assign(now, { name: next }));
        autosave.touch();
      }}
      onNew={onNew}
      stampActions={stampActions}
    />
  );
}
