import { createFileRoute, useNavigate } from '@tanstack/react-router';
import { useEffect, useRef, useState } from 'react';
import { FilesMenu } from '~/components/files-menu';
import { LoadingSheet, MissingWorkbook } from '~/components/sheet-states';
import { WorkbookEditor, type EditorHandle } from '~/editor/workbook-editor';
import type { OpenedWorkbook } from '~/files/opening';
import { useSession } from '~/lib/auth-client';
import { config } from '~/quadrille.config';
import { readShared } from '~/server/functions';
import { seo } from '~/utils/seo';

/** A workbook somebody shared by link: for looking, and maybe downloading. */
export const Route = createFileRoute('/s/$token')({
  loader: ({ params }) => readShared({ data: { token: params.token } }),
  head: ({ loaderData }) =>
    seo({
      title: `${loaderData?.name ?? 'Shared workbook'} — ${config.name}`,
      noindex: true
    }),
  headers: () => ({
    'x-robots-tag': 'noindex',
    'referrer-policy': 'no-referrer'
  }),
  pendingComponent: () => <LoadingSheet tools={false} />,
  component: SharedPage
});

function SharedPage() {
  const { token } = Route.useParams();
  const shared = Route.useLoaderData();
  const navigate = useNavigate();
  const [gone, setGone] = useState(!shared);
  const [failed, setFailed] = useState(false);
  const [workbook, setWorkbook] = useState<OpenedWorkbook | null>(null);
  const editor = useRef<EditorHandle>(null);
  const { data: session } = useSession();
  const who = session ? 'member' : 'unknown';

  useEffect(() => {
    if (!shared) return;
    let stopped = false;
    let revision = shared.revision;
    void import('~/files/remote').then(async ({ readContents, sharedUrl }) => {
      try {
        const stored = await readContents(sharedUrl(token), shared.hasOriginal);
        stored.doc.stamps = shared.stamps;
        if (!stopped)
          setWorkbook({ name: shared.name, doc: stored.doc, original: stored.original });
      } catch {
        if (!stopped) setFailed(true);
      }
    });
    // Newer saves show up here too, until the link is turned off.
    const timer = setInterval(async () => {
      if (document.visibilityState === 'hidden') return;
      try {
        const now = await readShared({ data: { token } });
        if (stopped) return;
        if (!now) return setGone(true);
        if (now.revision === revision) return;
        const { readContents, sharedUrl } = await import('~/files/remote');
        const { doc } = await readContents(sharedUrl(token), false);
        doc.stamps = now.stamps;
        revision = now.revision;
        if (!stopped) editor.current?.session?.replace(doc);
      } catch {
        // Offline for a moment; the next try is soon.
      }
    }, config.pen.pollSeconds * 1000);
    return () => {
      stopped = true;
      clearInterval(timer);
    };
  }, [shared, token]);

  if (gone || !shared)
    return (
      <MissingWorkbook
        title='This link is off'
        message='Whoever shared the workbook turned the link off or replaced it. Ask them for a new one.'
        action={`Open ${config.name}`}
        onHome={() => void navigate({ to: '/' })}
      />
    );
  if (failed)
    return (
      <MissingWorkbook
        title='The workbook didn’t load'
        message='Check your connection, then try again.'
        action='Try again'
        onHome={() => window.location.reload()}
      />
    );
  if (!workbook) return <LoadingSheet tools={false} />;
  return (
    <WorkbookEditor
      ref={editor}
      workbook={workbook}
      files={<FilesMenu who={who} />}
      readOnly
      canDownload={shared.canDownload}
      guardCsv
      status='Shared for looking'
    />
  );
}
