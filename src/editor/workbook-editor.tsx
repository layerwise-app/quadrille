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
import { EarlyCell } from '~/components/early-cell';
import { PoweredBy } from '~/components/powered-by';
import { SheetFrame, type FrameSheet } from '~/components/sheet-frame';
import { StartHint } from '~/components/start-hint';
import { Button } from '~/components/ui/button';
import {
  Menu,
  MenuCheck,
  MenuContent,
  MenuItem,
  MenuLine,
  MenuTrigger
} from '~/components/ui/menu';
import type { View } from '~/files/last-used';
import { UNTITLED } from '~/files/new-workbook';
import { useFilePicker, useOpening, type OpenedWorkbook } from '~/files/opening';
import { cn, modKey } from '~/lib/utils';
import { config } from '~/quadrille.config';
import type { WorkbookDoc } from '~/workbook/doc';
import type { Place, Snapshot } from '~/xlsx/types';
import { loadSheetFonts } from './fonts';
import { Changes } from './changes';
import { DownloadTip, useDownloadTip } from './download-tip';
import { takeEarly } from './early';
import { Help } from './help';
import { Receipt } from './receipt';
import type { EditorSession } from './session';
import { Shortcuts } from './shortcuts';
import { StampsPanel, type StampActions } from './stamps-panel';

const PrintView = lazy(() =>
  import('./print-view').then((m) => ({ default: m.PrintView }))
);

type PanelName = 'receipt' | 'changes' | 'stamps' | 'help';

export type EditorHandle = {
  session: EditorSession | null;
  doc: () => WorkbookDoc | null;
};

export type WorkbookEditorProps = {
  /** Null while it's looked up; the frame is there already */
  workbook: OpenedWorkbook | null;
  ref?: Ref<EditorHandle>;
  /** The menu behind the logo */
  files: ReactNode;
  /** An empty workbook that nobody touched, with a hint in its cells */
  isBlank?: boolean;
  /** Nobody is signed in, so the hint offers it */
  canSignIn?: boolean;
  /** Typing works before the editor is there */
  early?: boolean;
  /** Where somebody was in this workbook the last time */
  view?: View | null;
  readOnly: boolean;
  /** Why it can't be edited, or how it's saved */
  status: ReactNode;
  /** A strip under the top bar, such as who has the pen */
  notice?: ReactNode;
  onName?: (name: string) => void;
  onChange?: () => void;
  /** Somebody started to type into a cell */
  onEditing?: () => void;
  onSaveNow?: () => void;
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
  files,
  isBlank = false,
  canSignIn = false,
  early = false,
  view,
  readOnly,
  status,
  notice,
  onName,
  onChange,
  onEditing,
  onSaveNow,
  stampActions,
  me = '',
  canDownload = true,
  guardCsv = false,
  actions,
  menu
}: WorkbookEditorProps) {
  const container = useRef<HTMLDivElement>(null);
  const [session, setSession] = useState<EditorSession | null>(null);
  /** The values are on the screen, and the frame can go */
  const [isShown, setShown] = useState(false);
  const [failed, setFailed] = useState(false);
  const [version, setVersion] = useState(0);
  const [panel, setPanel] = useState<PanelName | null>(null);
  const [shortcuts, setShortcuts] = useState(false);
  const [printing, setPrinting] = useState<{
    snapshot: Snapshot;
    sheetId: string;
  } | null>(null);
  const [name, setName] = useState(workbook?.name ?? (isBlank ? UNTITLED : ''));
  const { resolvedTheme, setTheme } = useTheme();
  const dark = resolvedTheme === 'dark';
  const { settled } = useOpening();
  const pickFile = useFilePicker();
  const tip = useDownloadTip(!!workbook?.original && canDownload && !readOnly);
  const latest = useRef({ onChange, onEditing, readOnly, dark, view, tip });
  latest.current = { onChange, onEditing, readOnly, dark, view, tip };

  useImperativeHandle(
    ref,
    () => ({ session, doc: () => session?.save() ?? null }),
    [session]
  );

  const given = workbook?.name;
  useEffect(() => {
    if (given !== undefined) setName(given);
  }, [given]);

  useEffect(() => {
    if (import.meta.env.SSR || !workbook || !container.current) return;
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
          onChange: () => {
            latest.current.onChange?.();
            latest.current.tip.show();
          },
          onEditing: () => latest.current.onEditing?.(),
          onNotice: (message) => toast(message, { id: message }),
          onUpdate: () => setVersion((v) => v + 1)
        });
        setSession(current);
        if (import.meta.env.DEV)
          (window as { quadrille?: EditorSession }).quadrille = current;
        await current.rendered;
        if (gone) return;
        if (latest.current.view) current.goBack(latest.current.view);
        // The values are painted 2 frames later.
        requestAnimationFrame(() =>
          requestAnimationFrame(async () => {
            if (gone || !current) return;
            if (early) await takeEarly(current);
            if (gone) return;
            setShown(true);
            settled();
            const report = workbook.doc.report;
            if (report && !workbook.doc.checked) {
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
      setShown(false);
    };
    // The editor is started again only for another workbook.
  }, [workbook, early, settled]);

  useEffect(() => session?.setDark(dark), [session, dark]);
  useEffect(() => session?.setReadOnly(readOnly), [session, readOnly]);

  const download = useCallback(async () => {
    if (!session) return;
    try {
      const { buildFile, saveAs, XLSX_TYPE } = await import('~/files/client');
      const { bytes } = await buildFile(session.writeInput(workbook!.original));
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
      if (key === 'o' && !event.shiftKey) pickFile();
      else if (key === 's') onSaveNow?.();
      else if (key === 'p') print();
      else if (key === 'f') find();
      else if (key === '/') setShortcuts(true);
      else return;
      event.preventDefault();
      event.stopPropagation();
    };
    window.addEventListener('keydown', onKey, true);
    return () => window.removeEventListener('keydown', onKey, true);
  }, [onSaveNow, print, find, pickFile]);

  const show = (next: PanelName) =>
    setPanel((now) => (now === next ? null : next));
  const goTo = (place: Place) => {
    session?.goTo(place.sheetId, place);
    if (window.matchMedia('(max-width: 767px)').matches) setPanel(null);
  };
  const report = session?.report ?? workbook?.doc.report;
  const withStamps =
    config.features.stamps &&
    (stampActions !== undefined || (session?.stamps.length ?? 0) > 0);

  return (
    <div className='flex h-dvh flex-col overflow-hidden bg-paper'>
      <header className='flex h-11 shrink-0 items-center border-b'>
        {files}
        <span className='h-full w-[1.5px] shrink-0 bg-margin' />
        <div className='flex min-w-0 flex-1 items-baseline gap-3 px-1.5'>
          {/* The hint has the heading of an empty workbook. */}
          <div
            {...(isBlank ? {} : { role: 'heading', 'aria-level': 1 })}
            className={cn('min-w-0 text-sm font-semibold', isBlank && 'frame-start')}
          >
            {onName ? (
              <input
                aria-label='Workbook name'
                value={name}
                maxLength={120}
                spellCheck={false}
                onChange={(event) => setName(event.target.value)}
                onBlur={() => {
                  const next = name.trim() || given || UNTITLED;
                  setName(next);
                  if (next !== given) onName(next);
                }}
                onKeyDown={(event) => {
                  if (event.key === 'Enter') event.currentTarget.blur();
                  if (event.key === 'Escape') setName(given ?? '');
                }}
                className='field-sizing-content max-w-full min-w-12 truncate rounded-[2px] bg-transparent px-1.5 py-1 hover:bg-wash focus:bg-popover focus-visible:outline-offset-0'
              />
            ) : (
              <span className='block truncate px-1.5 py-1'>{name}</span>
            )}
          </div>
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
            onReceipt={report ? () => show('receipt') : undefined}
            onStamps={withStamps ? () => show('stamps') : undefined}
            onCsv={canDownload ? () => void downloadCsv() : undefined}
            onPrint={print}
            onShortcuts={() => setShortcuts(true)}
            onHelp={() => show('help')}
            onFind={find}
            readOnly={readOnly}
            dark={dark}
            onDark={(on) => setTheme(on ? 'dark' : 'light')}
          >
            {menu}
          </MenuOf>
          {canDownload ? (
            <div className='relative max-md:hidden'>
              <Button
                size='sm'
                aria-pressed={panel === 'changes'}
                onClick={() => show('changes')}
              >
                Download
              </Button>
              {tip.isOpen ? <DownloadTip className='top-full right-0 mt-2' /> : null}
            </div>
          ) : null}
        </div>
      </header>
      {notice}
      <div className='flex min-h-0 flex-1'>
        <div className='@container relative min-w-0 flex-1'>
          <div
            ref={container}
            data-editor-host
            className='quadrille-editor absolute inset-0 isolate'
          />
          {!isShown && !failed ? (
            <div role='status' data-early={early || undefined}>
              <span className='sr-only'>Loading the editor</span>
              <SheetFrame
                tools={!readOnly}
                isNew={isBlank}
                sheet={workbook && !isBlank ? inView(workbook.doc, view) : null}
              >
                {early ? <EarlyCell /> : null}
              </SheetFrame>
            </div>
          ) : null}
          {isBlank && !failed ? (
            <StartHint session={isShown ? session : null} canSignIn={canSignIn} />
          ) : null}
          <PoweredBy className='absolute right-3 bottom-2.5 max-md:hidden @max-[700px]:hidden' />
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
        {session && workbook && panel === 'receipt' && report ? (
          <Receipt
            fileName={workbook.doc.fileName}
            report={report}
            differences={session.differences}
            checked={session.checked}
            onGo={goTo}
            onClose={() => setPanel(null)}
          />
        ) : null}
        {session && workbook && panel === 'changes' ? (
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
        {panel === 'help' ? <Help onClose={() => setPanel(null)} /> : null}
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
          <div className='relative'>
            <Button
              variant='ghost'
              className='h-10 px-3'
              aria-pressed={panel === 'changes'}
              onClick={() => show('changes')}
            >
              <DownloadIcon />
              Download
            </Button>
            {tip.isOpen ? <DownloadTip className='right-0 bottom-full mb-2' /> : null}
          </div>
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

/** What the frame shows of a workbook until the editor does */
function inView({ snapshot, activeSheet }: WorkbookDoc, view?: View | null): FrameSheet | null {
  const sheet = snapshot.sheets[view?.sheetId ?? activeSheet];
  if (!sheet || (sheet.zoomRatio ?? 1) !== 1) return null;
  const isFrozen = !!sheet.freeze && (sheet.freeze.xSplit > 0 || sheet.freeze.ySplit > 0);
  const row = isFrozen ? 0 : (view?.top ?? 0);
  const column = isFrozen ? 0 : (view?.left ?? 0);
  return {
    row,
    column,
    gridLines: sheet.showGridlines !== 0,
    widths: Array.from({ length: 48 }, (_, i) => {
      const info = sheet.columnData?.[column + i];
      return info?.hd ? 0 : (info?.w ?? sheet.defaultColumnWidth ?? 80);
    }),
    heights: Array.from({ length: 108 }, (_, i) => {
      const info = sheet.rowData?.[row + i];
      return info?.hd ? 0 : (info?.ah ?? info?.h ?? sheet.defaultRowHeight ?? 20);
    })
  };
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
  onHelp: () => void;
  onReceipt?: () => void;
  onStamps?: () => void;
  onCsv?: () => void;
  onPrint: () => void;
  onShortcuts: () => void;
  onFind: () => void;
}) {
  const mod = modKey();
  return (
    <Menu>
      <MenuTrigger asChild>
        <Button variant='ghost' size='icon' aria-label='Menu' className='max-md:size-10'>
          <EllipsisIcon />
        </Button>
      </MenuTrigger>
      <MenuContent align='end' className='w-64'>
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
        <MenuItem onSelect={on.onHelp}>Help</MenuItem>
        <MenuItem onSelect={on.onShortcuts} shortcut={`${mod}/`}>
          Keyboard shortcuts
        </MenuItem>
        {config.features.darkTheme ? (
          <MenuCheck checked={dark} onCheckedChange={(on) => onDark(on === true)}>
            Dark paper
          </MenuCheck>
        ) : null}
      </MenuContent>
    </Menu>
  );
}
