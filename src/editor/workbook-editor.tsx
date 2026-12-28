import { Link } from '@tanstack/react-router';
import {
  DownloadIcon,
  EllipsisIcon,
  Redo2Icon,
  SearchIcon,
  Undo2Icon
} from 'lucide-react';
import { useTheme } from 'next-themes';
import {
  lazy,
  Suspense,
  useCallback,
  useEffect,
  useImperativeHandle,
  useRef,
  useState,
  type ReactNode,
  type Ref
} from 'react';
import { toast } from 'sonner';
import { Logo } from '~/components/logo';
import { PaperGrid, SHEET_SHAPE } from '~/components/paper-grid';
import { Button } from '~/components/ui/button';
import {
  Menu,
  MenuCheck,
  MenuContent,
  MenuItem,
  MenuLine,
  MenuTrigger
} from '~/components/ui/menu';
import { useFilePicker, useOpening, type OpenedWorkbook } from '~/files/opening';
import { config } from '~/quadrille.config';
import type { WorkbookDoc } from '~/workbook/doc';
import type { Place, Snapshot } from '~/xlsx/types';
import { loadSheetFonts } from './fonts';
import { Changes } from './changes';
import { Receipt } from './receipt';
import type { EditorSession } from './session';
import { Shortcuts } from './shortcuts';
import { StampsPanel, type StampActions } from './stamps-panel';

const PrintView = lazy(() =>
  import('./print-view').then((m) => ({ default: m.PrintView }))
);

type PanelName = 'receipt' | 'changes' | 'stamps';

export type EditorHandle = {
  session: EditorSession | null;
  doc: () => WorkbookDoc | null;
};

export type WorkbookEditorProps = {
  workbook: OpenedWorkbook;
  ref?: Ref<EditorHandle>;
  /** Where the logo leads */
  home: '/' | '/dashboard';
  readOnly: boolean;
  /** Why it can't be edited, or how it's saved */
  status: ReactNode;
  /** A strip under the top bar, such as who has the pen */
  notice?: ReactNode;
  onName?: (name: string) => void;
  onChange?: () => void;
  onSaveNow?: () => void;
  onNew?: () => void;
  stampActions?: (session: EditorSession) => StampActions;
  /** Name to suggest on stamps */
  me?: string;
  canDownload?: boolean;
  /** The text came from somebody else, so a .csv must not run it */
  guardCsv?: boolean;
  /** Buttons before Download, such as Share */
  actions?: ReactNode;
  menu?: ReactNode;
};

/** The editor: name and actions on top, the sheet, and slips beside it. */
export function WorkbookEditor({
  workbook,
  ref,
  home,
  readOnly,
  status,
  notice,
  onName,
  onChange,
  onSaveNow,
  onNew,
  stampActions,
  me = '',
  canDownload = true,
  guardCsv = false,
  actions,
  menu
}: WorkbookEditorProps) {
  const container = useRef<HTMLDivElement>(null);
  const [session, setSession] = useState<EditorSession | null>(null);
  const [failed, setFailed] = useState(false);
  const [version, setVersion] = useState(0);
  const [panel, setPanel] = useState<PanelName | null>(null);
  const [shortcuts, setShortcuts] = useState(false);
  const [printing, setPrinting] = useState<{
    snapshot: Snapshot;
    sheetId: string;
  } | null>(null);
  const [name, setName] = useState(workbook.name);
  const { resolvedTheme, setTheme } = useTheme();
  const dark = resolvedTheme === 'dark';
  const { settled, isOpening } = useOpening();
  const pickFile = useFilePicker();
  const latest = useRef({ onChange, readOnly, dark });
  latest.current = { onChange, readOnly, dark };

  useImperativeHandle(
    ref,
    () => ({ session, doc: () => session?.save() ?? null }),
    [session]
  );

  useEffect(() => setName(workbook.name), [workbook.name]);

  useEffect(() => {
    if (import.meta.env.SSR || !container.current) return;
    let current: EditorSession | null = null;
    let gone = false;
    const compact = window.matchMedia('(max-width: 767px)').matches;
    // A fresh element each time: the editor leaves traces in the old one.
    const host = document.createElement('div');
    host.className = 'absolute inset-0';
    container.current.appendChild(host);
    void import('./session')
      .then(async ({ EditorSession }) => {
        await loadSheetFonts();
        if (gone) return;
        current = new EditorSession({
          container: host,
          doc: workbook.doc,
          dark: latest.current.dark,
          compact,
          readOnly: latest.current.readOnly,
          original: () => workbook.original,
          onChange: () => latest.current.onChange?.(),
          onNotice: (message) => toast(message, { id: message }),
          onUpdate: () => setVersion((v) => v + 1)
        });
        setSession(current);
        if (import.meta.env.DEV)
          (window as { quadrille?: EditorSession }).quadrille = current;
        await current.rendered;
        if (gone) return;
        // The values are painted 2 frames later.
        requestAnimationFrame(() =>
          requestAnimationFrame(() => {
            if (gone) return;
            settled();
            const report = workbook.doc.report;
            if (report && !workbook.doc.checked && !gone) {
              if (!compact) setPanel('receipt');
              setTimeout(() => void current?.compare(), 300);
            }
          })
        );
      })
      .catch((error: unknown) => {
        console.error(error);
        if (!gone) setFailed(true);
        settled();
      });
    return () => {
      gone = true;
      current?.dispose();
      host.remove();
      setSession(null);
    };
    // The editor is started again only for another workbook.
  }, [workbook, settled]);

  useEffect(() => session?.setDark(dark), [session, dark]);
  useEffect(() => session?.setReadOnly(readOnly), [session, readOnly]);

  const download = useCallback(async () => {
    if (!session) return;
    try {
      const { buildFile, saveAs, XLSX_TYPE } = await import('~/files/client');
      const { bytes } = await buildFile(session.writeInput(workbook.original));
      saveAs(bytes, `${fileName(name)}.xlsx`, XLSX_TYPE);
    } catch (error) {
      console.error(error);
      toast('The file couldn’t be written. Your work is kept; try again.');
    }
  }, [session, workbook, name]);

  const downloadCsv = useCallback(async () => {
    if (!session) return;
    const sheet = session.workbook.getActiveSheet();
    const { buildCsv, saveAs } = await import('~/files/client');
    const bytes = await buildCsv(
      session.writeInput(null),
      sheet.getSheetId(),
      guardCsv
    );
    saveAs(
      bytes,
      `${fileName(name)} - ${fileName(sheet.getSheetName())}.csv`,
      'text/csv'
    );
  }, [session, name, guardCsv]);

  const print = useCallback(() => {
    if (!session) return;
    const doc = session.save();
    setPrinting({ snapshot: doc.snapshot, sheetId: doc.activeSheet });
  }, [session]);

  const find = useCallback(
    () => void session?.run('ui.operation.open-find-dialog'),
    [session]
  );

  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (!(event.metaKey || event.ctrlKey) || event.altKey) return;
      const key = event.key.toLowerCase();
      if (key === 's') onSaveNow?.();
      else if (key === 'p') print();
      else if (key === 'f') find();
      else if (key === '/') setShortcuts(true);
      else return;
      event.preventDefault();
      event.stopPropagation();
    };
    window.addEventListener('keydown', onKey, true);
    return () => window.removeEventListener('keydown', onKey, true);
  }, [onSaveNow, print, find]);

  const show = (next: PanelName) =>
    setPanel((now) => (now === next ? null : next));
  const goTo = (place: Place) => {
    session?.goTo(place.sheetId, place);
    if (window.matchMedia('(max-width: 767px)').matches) setPanel(null);
  };
  const report = session?.report ?? workbook.doc.report;
  const withStamps =
    config.features.stamps &&
    (stampActions !== undefined || (session?.stamps.length ?? 0) > 0);

  return (
    <div className='flex h-dvh flex-col overflow-hidden bg-paper'>
      <header className='flex h-11 shrink-0 items-center border-b'>
        <Link
          to={home}
          aria-label={home === '/' ? `${config.name} home` : 'All workbooks'}
          className='flex h-full w-[46px] shrink-0 items-center justify-center hover:bg-wash focus-visible:outline-offset-[-2px]'
        >
          <Logo className='size-6' />
        </Link>
        <span className='h-full w-[1.5px] shrink-0 bg-margin' />
        <div className='flex min-w-0 flex-1 items-baseline gap-3 px-1.5'>
          <h1 className='min-w-0 text-sm font-semibold'>
            {onName ? (
              <input
                aria-label='Workbook name'
                value={name}
                maxLength={120}
                spellCheck={false}
                onChange={(event) => setName(event.target.value)}
                onBlur={() => {
                  const next = name.trim() || workbook.name;
                  setName(next);
                  if (next !== workbook.name) onName(next);
                }}
                onKeyDown={(event) => {
                  if (event.key === 'Enter') event.currentTarget.blur();
                  if (event.key === 'Escape') setName(workbook.name);
                }}
                className='field-sizing-content max-w-full min-w-12 truncate rounded-[2px] bg-transparent px-1.5 py-1 hover:bg-wash focus:bg-popover focus-visible:outline-offset-0'
              />
            ) : (
              <span className='block truncate px-1.5 py-1'>{name}</span>
            )}
          </h1>
          <div className='shrink-0 truncate text-xs text-soft'>{status}</div>
        </div>
        <div className='flex shrink-0 items-center gap-1 pr-2'>
          <div className='flex items-center gap-1 max-md:hidden'>
            {report ? (
              <Button
                variant='ghost'
                size='sm'
                aria-pressed={panel === 'receipt'}
                onClick={() => show('receipt')}
              >
                Receipt
              </Button>
            ) : null}
            {withStamps ? (
              <Button
                variant='ghost'
                size='sm'
                aria-pressed={panel === 'stamps'}
                onClick={() => show('stamps')}
              >
                Stamps
              </Button>
            ) : null}
          </div>
          {actions}
          <MenuOf
            onOpenFile={pickFile}
            onNew={onNew}
            onReceipt={report ? () => show('receipt') : undefined}
            onStamps={withStamps ? () => show('stamps') : undefined}
            onCsv={canDownload ? () => void downloadCsv() : undefined}
            onPrint={print}
            onShortcuts={() => setShortcuts(true)}
            onFind={find}
            readOnly={readOnly}
            dark={dark}
            onDark={(on) => setTheme(on ? 'dark' : 'light')}
          >
            {menu}
          </MenuOf>
          {canDownload ? (
          <Button
            size='sm'
            aria-pressed={panel === 'changes'}
            onClick={() => show('changes')}
            disabled={!session}
            className='max-md:hidden'
          >
            Download
          </Button>
          ) : null}
        </div>
      </header>
      {notice}
      <div className='flex min-h-0 flex-1'>
        <div className='relative min-w-0 flex-1'>
          <div
            ref={container}
            data-compact-hint
            className='quadrille-editor absolute inset-0'
          />
          {!session && !isOpening && !failed ? (
            <div role='status' className='absolute inset-0 flex flex-col'>
              <span className='sr-only'>Loading the editor</span>
              <div className='h-[68px] shrink-0 border-b bg-desk max-md:h-8' />
              <PaperGrid shape={SHEET_SHAPE} className='min-h-0 w-full flex-1' />
            </div>
          ) : null}
          {failed ? (
            <div
              role='alert'
              className='absolute inset-0 grid place-content-center gap-3 bg-paper p-6 text-center'
            >
              <p className='font-heading text-2xl'>The editor didn’t load</p>
              <p className='text-sm text-soft'>
                Your workbook is safe. Check your connection and reload.
              </p>
              <Button className='mx-auto' onClick={() => location.reload()}>
                Reload
              </Button>
            </div>
          ) : null}
        </div>
        {session && panel === 'receipt' && report ? (
          <Receipt
            fileName={workbook.doc.fileName}
            report={report}
            differences={session.differences}
            checked={session.checked}
            onGo={goTo}
            onClose={() => setPanel(null)}
          />
        ) : null}
        {session && panel === 'changes' ? (
          <Changes
            session={session}
            version={version}
            original={workbook.original}
            canEdit={!readOnly}
            canDownload={canDownload}
            onDownload={download}
            onClose={() => setPanel(null)}
          />
        ) : null}
        {session && panel === 'stamps' ? (
          <StampsPanel
            session={session}
            version={version}
            actions={stampActions?.(session) ?? null}
            me={me}
            onClose={() => setPanel(null)}
          />
        ) : null}
      </div>
      <nav
        aria-label='Actions'
        className='flex h-12 shrink-0 items-center justify-between border-t bg-paper px-2 pb-[env(safe-area-inset-bottom)] md:hidden'
      >
        {!readOnly ? (
          <>
            <Button
              variant='ghost'
              className='size-10 px-0'
              aria-label='Undo'
              onClick={() => void session?.undo()}
            >
              <Undo2Icon />
            </Button>
            <Button
              variant='ghost'
              className='size-10 px-0'
              aria-label='Redo'
              onClick={() => void session?.redo()}
            >
              <Redo2Icon />
            </Button>
          </>
        ) : null}
        <Button
          variant='ghost'
          className='size-10 px-0'
          aria-label={readOnly ? 'Find' : 'Find and replace'}
          onClick={find}
        >
          <SearchIcon />
        </Button>
        {report ? (
          <Button
            variant='ghost'
            className='h-10 px-3'
            aria-pressed={panel === 'receipt'}
            onClick={() => show('receipt')}
          >
            Receipt
          </Button>
        ) : null}
        {canDownload ? (
        <Button
          variant='ghost'
          className='h-10 px-3'
          aria-pressed={panel === 'changes'}
          disabled={!session}
          onClick={() => show('changes')}
        >
          <DownloadIcon />
          Download
        </Button>
        ) : null}
      </nav>
      <Shortcuts open={shortcuts} onOpenChange={setShortcuts} />
      {printing ? (
        <Suspense fallback={null}>
          <PrintView {...printing} name={name} onClose={() => setPrinting(null)} />
        </Suspense>
      ) : null}
    </div>
  );
}

const fileName = (name: string) =>
  name.replace(/[\\/:*?"<>|\p{Cc}]/gu, ' ').trim() || 'Workbook';

function MenuOf({
  children,
  dark,
  onDark,
  ...on
}: {
  children?: ReactNode;
  dark: boolean;
  onDark: (dark: boolean) => void;
  readOnly: boolean;
  onOpenFile: () => void;
  onNew?: () => void;
  onReceipt?: () => void;
  onStamps?: () => void;
  onCsv?: () => void;
  onPrint: () => void;
  onShortcuts: () => void;
  onFind: () => void;
}) {
  const mod =
    typeof navigator !== 'undefined' &&
    /Mac|iPhone|iPad/.test(navigator.userAgent)
      ? '⌘'
      : 'Ctrl+';
  return (
    <Menu>
      <MenuTrigger asChild>
        <Button variant='ghost' size='icon' aria-label='Menu' className='max-md:size-10'>
          <EllipsisIcon />
        </Button>
      </MenuTrigger>
      <MenuContent align='end' className='w-64'>
        <MenuItem onSelect={on.onOpenFile}>Open a file</MenuItem>
        {on.onNew ? <MenuItem onSelect={on.onNew}>New workbook</MenuItem> : null}
        <MenuLine />
        {children}
        <MenuItem onSelect={on.onFind} shortcut={`${mod}F`}>
          {on.readOnly ? 'Find' : 'Find and replace'}
        </MenuItem>
        {on.onReceipt ? (
          <MenuItem onSelect={on.onReceipt}>Receipt</MenuItem>
        ) : null}
        {on.onStamps ? <MenuItem onSelect={on.onStamps}>Stamps</MenuItem> : null}
        <MenuLine />
        {on.onCsv ? (
          <MenuItem onSelect={on.onCsv}>Download this sheet as .csv</MenuItem>
        ) : null}
        <MenuItem onSelect={on.onPrint} shortcut={`${mod}P`}>
          Print or save as PDF
        </MenuItem>
        <MenuLine />
        <MenuItem onSelect={on.onShortcuts} shortcut={`${mod}/`}>
          Keyboard shortcuts
        </MenuItem>
        {config.features.darkTheme ? (
          <MenuCheck checked={dark} onCheckedChange={(on) => onDark(on === true)}>
            Dark paper
          </MenuCheck>
        ) : null}
        <MenuLine />
        <MenuItem asChild>
          <a
            href='https://layerwise.app'
            target='_blank'
            rel='noopener'
            className='text-soft'
          >
            Powered by Layerwise
          </a>
        </MenuItem>
      </MenuContent>
    </Menu>
  );
}
