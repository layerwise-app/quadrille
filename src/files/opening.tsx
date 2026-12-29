import { useNavigate } from '@tanstack/react-router';
import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode
} from 'react';
import { MOVE_MS, reducedMotion } from '~/components/paper-grid';
import { OpeningScreen } from '~/components/opening-screen';
import { samples } from '~/samples';
import { isBlankAddress } from './new-workbook';
import type { StoredWorkbook } from '~/workbook/doc';
import type { Layout } from '~/xlsx/read';

export type OpenedWorkbook = StoredWorkbook & { name: string };

export type Opening = {
  fileName: string;
  progress: number;
  label: string;
  layout: Layout | null;
  /** The editor shows the values; the drawn grid can go */
  settled: boolean;
  refused: { title: string; message: string } | null;
};

/** Stores an opened file somewhere and returns the page that shows it. */
export type Destination = (
  opened: OpenedWorkbook
) => Promise<{ to: string; params: { id: string } }>;

type OpenContext = {
  openFile: (file: File) => void;
  openSample: (id: string) => void;
  /** Called by the editor when the values are on screen */
  settled: () => void;
  isOpening: boolean;
  /** Where dropped files go; null means this browser */
  setDestination: (destination: Destination | null) => void;
};

const Context = createContext<OpenContext | null>(null);

/** Workbooks on their way from the file to the editor page. */
const handoff = new Map<string, OpenedWorkbook>();
export const putOpened = (id: string, workbook: OpenedWorkbook) =>
  void handoff.set(id, workbook);
export function takeOpened(id: string): OpenedWorkbook | undefined {
  const found = handoff.get(id);
  // React may mount a page twice in development, so it isn't removed at once.
  setTimeout(() => handoff.delete(id), 100);
  return found;
}

export function useOpening(): OpenContext {
  const context = useContext(Context);
  if (!context) throw new Error('useOpening needs an OpeningProvider');
  return context;
}

const inThisBrowser: Destination = async (opened) => {
  const [{ keepStorage, saveLocal }, { newId }] = await Promise.all([
    import('./local-store'),
    import('~/lib/ids')
  ]);
  const id = newId();
  putOpened(id, opened);
  // Saved in the background; the sheet doesn't wait for it.
  void saveLocal(id, opened.name, opened.doc, opened.original).then(keepStorage);
  return { to: '/sheet/$id', params: { id } };
};

export function OpeningProvider({ children }: { children: ReactNode }) {
  const navigate = useNavigate();
  const [opening, setOpening] = useState<Opening | null>(null);
  const [dragging, setDragging] = useState(false);
  const destination = useRef<Destination | null>(null);
  const abort = useRef<AbortController | null>(null);

  const start = useCallback(
    async (
      fileName: string,
      read: (signal: AbortSignal) => Promise<Uint8Array>,
      overlay?: string
    ) => {
      abort.current?.abort();
      const control = new AbortController();
      abort.current = control;
      const update = (change: Partial<Opening>) =>
        setOpening((now) =>
          now && !control.signal.aborted ? { ...now, ...change } : now
        );
      setOpening({
        fileName,
        progress: 0,
        label: 'Reading the file',
        layout: null,
        settled: false,
        refused: null
      });
      try {
        const [{ openFile }, bytes] = await Promise.all([
          import('./client'),
          read(control.signal)
        ]);
        let moved = 0;
        const opened = await openFile(bytes, fileName, {
          signal: control.signal,
          onLayout: (layout) => {
            moved = performance.now();
            update({ layout });
          },
          onProgress: (progress, label) => update({ progress, label })
        });
        const { applySampleExtras } = await import('~/samples/extras');
        const isCsv = 'csv' in opened;
        const workbook: OpenedWorkbook = {
          name: opened.snapshot.name,
          original: isCsv ? null : bytes,
          doc: {
            version: 1,
            snapshot: opened.snapshot,
            ops: [],
            report: opened.report,
            fileName,
            differences: [],
            checked: isCsv,
            activeSheet: opened.activeSheet,
            stamps: []
          }
        };
        if (overlay) await applySampleExtras(overlay, workbook.doc);
        const left = moved && !reducedMotion()
          ? MOVE_MS - (performance.now() - moved)
          : 0;
        if (left > 0) await new Promise((r) => setTimeout(r, left));
        if (control.signal.aborted) return;
        update({ progress: 1, label: 'Placing the values' });
        const next = await (destination.current ?? inThisBrowser)(workbook);
        // Nobody wants to go back to an empty workbook.
        const replace = isBlankAddress(window.location.pathname);
        await navigate({ ...next, replace } as never);
      } catch (error) {
        if (control.signal.aborted) return;
        const refused = error instanceof Error && 'reason' in error;
        update({
          refused: {
            title: refused
              ? `“${fileName}” wasn’t opened`
              : 'Something went wrong',
            message: refused
              ? error.message
              : 'The file couldn’t be opened. Check your connection and try again.'
          }
        });
        if (!refused) console.error(error);
      }
    },
    [navigate]
  );

  const openFile = useCallback(
    (file: File) =>
      void start(file.name, async () => new Uint8Array(await file.arrayBuffer())),
    [start]
  );

  const openSample = useCallback(
    (id: string) => {
      const sample = samples.find((s) => s.id === id);
      if (!sample) return;
      void start(
        sample.file,
        async (signal) => {
          const response = await fetch(`/samples/${sample.file}`, { signal });
          if (!response.ok) throw new Error(`Sample: ${response.status}`);
          return new Uint8Array(await response.arrayBuffer());
        },
        sample.id
      );
    },
    [start]
  );

  useEffect(() => {
    const hasFile = (event: DragEvent) =>
      event.dataTransfer?.types.includes('Files') ?? false;
    let depth = 0;
    const enter = (event: DragEvent) => {
      if (!hasFile(event)) return;
      depth++;
      setDragging(true);
    };
    const leave = (event: DragEvent) => {
      if (!hasFile(event)) return;
      depth = Math.max(0, depth - 1);
      if (!depth) setDragging(false);
    };
    const over = (event: DragEvent) => {
      if (!hasFile(event)) return;
      event.preventDefault();
      event.stopPropagation();
      event.dataTransfer!.dropEffect = 'copy';
    };
    const drop = (event: DragEvent) => {
      if (!hasFile(event)) return;
      event.preventDefault();
      event.stopPropagation();
      depth = 0;
      setDragging(false);
      const file = event.dataTransfer?.files[0];
      if (file) openFile(file);
    };
    const options = { capture: true };
    window.addEventListener('dragenter', enter, options);
    window.addEventListener('dragleave', leave, options);
    window.addEventListener('dragover', over, options);
    window.addEventListener('drop', drop, options);
    return () => {
      window.removeEventListener('dragenter', enter, options);
      window.removeEventListener('dragleave', leave, options);
      window.removeEventListener('dragover', over, options);
      window.removeEventListener('drop', drop, options);
    };
  }, [openFile]);

  const settled = useCallback(() => {
    setOpening((now) => (now && !now.refused ? { ...now, settled: true } : now));
    setTimeout(
      () => setOpening((now) => (now?.settled ? null : now)),
      reducedMotion() ? 0 : 160
    );
  }, []);

  const close = useCallback(() => {
    abort.current?.abort();
    setOpening(null);
  }, []);

  const value = useMemo<OpenContext>(
    () => ({
      openFile,
      openSample,
      settled,
      isOpening: opening !== null,
      setDestination: (next) => {
        destination.current = next;
      }
    }),
    [openFile, openSample, settled, opening !== null]
  );

  return (
    <Context.Provider value={value}>
      {children}
      {opening ? (
        <OpeningScreen opening={opening} onClose={close} />
      ) : null}
      {dragging && !opening ? (
        <div className='pointer-events-none fixed inset-0 z-[1200] border-[3px] border-[var(--margin)]'>
          <p className='absolute bottom-6 left-1/2 -translate-x-1/2 rounded-[3px] bg-primary px-4 py-2 text-sm font-medium text-primary-foreground'>
            Drop the file to open it
          </p>
        </div>
      ) : null}
    </Context.Provider>
  );
}

/** What a file picker offers */
export const FILE_TYPES = '.xlsx,.csv,.tsv,.xls,.xlsm';

/** A button that picks a file, for people who don't drag. */
export function useFilePicker(): () => void {
  const { openFile } = useOpening();
  return useCallback(() => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = FILE_TYPES;
    input.onchange = () => {
      const file = input.files?.[0];
      if (file) openFile(file);
    };
    input.click();
  }, [openFile]);
}
