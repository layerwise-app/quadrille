import { createFileRoute, Link, useNavigate } from '@tanstack/react-router';
import { useCallback, useEffect, useRef, useState } from 'react';
import { toast } from 'sonner';
import { TeamStatus } from '~/components/save-status';
import { LoadingSheet, MissingWorkbook } from '~/components/sheet-states';
import { ShareDialog } from '~/components/share-dialog';
import { NameDialog } from '~/components/small-dialogs';
import { Button } from '~/components/ui/button';
import { MenuItem, MenuLine } from '~/components/ui/menu';
import type { EditorSession } from '~/editor/session';
import type { StampActions } from '~/editor/stamps-panel';
import { WorkbookEditor, type EditorHandle } from '~/editor/workbook-editor';
import { takeOpened, type OpenedWorkbook } from '~/files/opening';
import type { TeamState, TeamWorkbook } from '~/files/team-workbook';
import { useWorkspaceFiles } from '~/files/use-workspace-files';
import { config } from '~/quadrille.config';
import {
  approveStamp,
  listApprovers,
  nameVersion,
  removeStamp,
  renameWorkbook,
  requestStamp
} from '~/server/functions';
import { seo } from '~/utils/seo';
import { quoteSheet, rangeName } from '~/xlsx/refs';

export const Route = createFileRoute('/dashboard/w/$id/')({
  ssr: false,
  head: () => seo({ title: `Workbook — ${config.name}`, noindex: true }),
  pendingComponent: LoadingSheet,
  component: () => {
    const { id } = Route.useParams();
    return <TeamWorkbookPage key={id} id={id} />;
  }
});

function TeamWorkbookPage({ id }: { id: string }) {
  const { user } = Route.useRouteContext();
  const navigate = useNavigate();
  const [workbook, setWorkbook] = useState<OpenedWorkbook | null>(null);
  const [state, setState] = useState<TeamState | null>(null);
  const [problem, setProblem] = useState<'gone' | 'failed' | null>(null);
  const [dialog, setDialog] = useState<'share' | 'version' | null>(null);
  const [approvers, setApprovers] = useState<{ id: string; name: string }[]>([]);
  const team = useRef<TeamWorkbook | null>(null);
  const editor = useRef<EditorHandle>(null);
  const canEditRole = state !== null && state.info.role !== 'viewer';
  const { create } = useWorkspaceFiles(
    canEditRole ? state.info.workspaceId : null,
    null
  );

  useEffect(() => {
    let stopped = false;
    const opened = takeOpened(id);
    void import('~/files/team-workbook')
      .then(({ TeamWorkbook }) =>
        TeamWorkbook.open(
          id,
          {
            onState: setState,
            onNotice: (message) => toast(message, { id: message }),
            onGone: () => setProblem('gone'),
            onCopy: (copy) =>
              toast(
                `This workbook was being edited somewhere else, so your changes went into a copy: “${copy.name}”.`,
                {
                  duration: Infinity,
                  closeButton: true,
                  action: {
                    label: 'Open',
                    onClick: () =>
                      void navigate({
                        to: '/dashboard/w/$id',
                        params: { id: copy.id }
                      })
                  }
                }
              )
          },
          opened
        )
      )
      .then((result) => {
        if (stopped) return result.team.stop();
        team.current = result.team;
        setState(result.team.state);
        setWorkbook(result.workbook);
      })
      .catch((error: unknown) => {
        if (stopped) return;
        const known = error instanceof Error && /doesn’t exist/.test(error.message);
        if (!known) console.error(error);
        setProblem(known ? 'gone' : 'failed');
      });
    if (config.features.stamps)
      listApprovers({ data: { id } }).then(setApprovers, () => {});
    return () => {
      stopped = true;
      team.current?.stop();
      team.current = null;
    };
  }, [id, navigate]);

  // Changes are in the browser before the page closes; this asks for time to
  // send them too.
  useEffect(() => {
    const warn = (event: BeforeUnloadEvent) => {
      if (!team.current?.autosave.isDirty()) return;
      void team.current.autosave.flush();
      event.preventDefault();
    };
    window.addEventListener('beforeunload', warn);
    return () => window.removeEventListener('beforeunload', warn);
  }, []);

  const role = state?.info.role;
  const mayStamp = state?.info.canApprove ?? false;
  const stampActions = useCallback(
    (session: EditorSession): StampActions => ({
      approvers,
      canAsk: role !== 'viewer',
      canStamp: (stamp) =>
        mayStamp && (!stamp.approverId || stamp.approverId === user.id),
      canRemove: (stamp) =>
        role !== 'viewer' &&
        (!stamp.stampedAt ||
          role === 'owner' ||
          (mayStamp && (!stamp.approverId || stamp.approverId === user.id))),
      request: async (stamp) => {
        await team.current?.settled();
        const name = session.live.sheets[stamp.sheetId]?.name ?? '';
        const made = await requestStamp({
          data: {
            id,
            sheetId: stamp.sheetId,
            range: stamp.range,
            rangeName: `${quoteSheet(name)}!${rangeName(stamp.range)}`.slice(0, 200),
            approverId: stamp.approverId
          }
        });
        // The page may have heard of it from the server already.
        session.editStamps([
          ...session.stamps.filter((s) => s.id !== made.id),
          { ...stamp, id: made.id }
        ]);
        if (made.sent)
          toast(made.sent === 1 ? 'They got an email.' : `${made.sent} people got an email.`);
      },
      approve: async (stamp) => {
        const revision = (await team.current?.settled()) ?? 0;
        const fingerprint = session.fingerprint(stamp.sheetId, stamp.range);
        const { stampedAt } = await approveStamp({
          data: { id, stampId: stamp.id, revision, fingerprint }
        });
        session.editStamps(
          session.stamps.map((s) =>
            s.id === stamp.id
              ? { ...s, stampedBy: user.name, stampedAt, fingerprint }
              : s
          )
        );
      },
      remove: async (stamp) => {
        await removeStamp({ data: { id, stampId: stamp.id } });
        session.editStamps(session.stamps.filter((s) => s.id !== stamp.id));
      }
    }),
    [approvers, id, mayStamp, role, user.id, user.name]
  );

  if (problem === 'gone')
    return (
      <MissingWorkbook
        title='This workbook isn’t here'
        message='It may have been moved to Trash, or you don’t have access to it.'
        action='Go to your workbooks'
        onHome={() => void navigate({ to: '/dashboard' })}
      />
    );
  if (problem === 'failed')
    return (
      <MissingWorkbook
        title='The workbook didn’t load'
        message='Check your connection, then try again. Changes from your last visit are kept in this browser.'
        action='Try again'
        onHome={() => window.location.reload()}
      />
    );
  if (!workbook || !state) return <LoadingSheet />;

  return (
    <>
      <WorkbookEditor
        ref={(handle) => {
          editor.current = handle;
          if (team.current) team.current.session = handle?.session ?? null;
        }}
        workbook={workbook}
        home='/dashboard'
        readOnly={!state.canEdit}
        status={<TeamStatus state={state} />}
        notice={<PenNotice state={state} team={team} />}
        onChange={() => team.current?.changed()}
        onSaveNow={() => void team.current?.autosave.flush()}
        onNew={canEditRole ? create : undefined}
        onName={
          canEditRole
            ? (name) => {
                team.current?.rename(name);
                renameWorkbook({ data: { id, name } }).catch((error: unknown) =>
                  toast(
                    error instanceof Error
                      ? error.message
                      : 'The name wasn’t changed.'
                  )
                );
              }
            : undefined
        }
        stampActions={config.features.stamps ? stampActions : undefined}
        me={user.name}
        actions={
          config.features.shareLinks && canEditRole ? (
            <Button
              variant='ghost'
              size='sm'
              onClick={() => setDialog('share')}
              className='max-md:h-10'
            >
              Share
            </Button>
          ) : null
        }
        menu={
          <>
            <MenuItem asChild>
              <Link to='/dashboard/w/$id/versions' params={{ id }}>
                Versions
              </Link>
            </MenuItem>
            {canEditRole ? (
              <MenuItem onSelect={() => setDialog('version')}>
                Name this version
              </MenuItem>
            ) : null}
            <MenuLine />
          </>
        }
      />
      {dialog === 'share' ? (
        <ShareDialog id={id} onClose={() => setDialog(null)} />
      ) : null}
      {dialog === 'version' ? (
        <NameDialog
          title='Name this version'
          description={`Named versions are kept longest. A workbook keeps ${config.versions.keep} versions.`}
          name=''
          action='Save the version'
          onClose={() => setDialog(null)}
          onName={async (name) => {
            try {
              await team.current?.settled();
              await nameVersion({ data: { id, name } });
              toast(`“${name}” is saved under Versions.`);
            } catch (error) {
              toast(error instanceof Error ? error.message : 'That didn’t work.');
            }
          }}
        />
      ) : null}
    </>
  );
}

/** Says who has the pen, in a line under the top bar. */
function PenNotice({
  state,
  team
}: {
  state: TeamState;
  team: { current: TeamWorkbook | null };
}) {
  const [busy, setBusy] = useState(false);
  const { pen, role } = state.info;
  const act = async (what: () => Promise<unknown> | undefined) => {
    setBusy(true);
    try {
      await what();
    } catch (error) {
      toast(error instanceof Error ? error.message : 'That didn’t work.');
    }
    setBusy(false);
  };
  const strip =
    'flex shrink-0 flex-wrap items-center gap-x-3 gap-y-1 border-b bg-wash px-3 py-1.5 text-[13px]';
  if (state.canEdit && pen.ask && !pen.ask.mine && !pen.ask.kept && pen.holder === 'me')
    return (
      <div role='status' className={strip}>
        {pen.ask.name} asks for the pen.
        <Button
          size='sm'
          disabled={busy}
          onClick={() => void act(() => team.current?.answer(true))}
        >
          Give the pen
        </Button>
        <Button
          size='sm'
          variant='outline'
          disabled={busy}
          onClick={() => void act(() => team.current?.answer(false))}
        >
          Keep it for now
        </Button>
      </div>
    );
  if (role === 'viewer')
    return pen.holder === 'other' ? (
      <div role='status' className={strip}>
        {pen.name} is editing. New saves show up here every{' '}
        {config.pen.pollSeconds} seconds.
      </div>
    ) : null;
  if (state.canEdit) return null;
  const elsewhere = pen.holder === 'me-elsewhere';
  return (
    <div role='status' className={strip}>
      <span className='text-pretty'>
        {elsewhere
          ? 'You’re editing this in another tab or on another device.'
          : `${pen.name} has the pen. 1 person edits at a time, and new saves show up here every ${config.pen.pollSeconds} seconds.`}
      </span>
      {pen.ask?.mine ? (
        <span className='font-medium'>
          {pen.ask.kept
            ? `${pen.name} is keeping it for now. You get it ${config.pen.holdSeconds} seconds after the last change.`
            : 'You asked for it.'}
        </span>
      ) : (
        <Button
          size='sm'
          variant='outline'
          disabled={busy}
          onClick={() => void act(() => team.current?.ask())}
        >
          {elsewhere ? 'Edit here instead' : 'Ask for the pen'}
        </Button>
      )}
    </div>
  );
}
