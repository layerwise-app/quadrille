import { useTheme } from 'next-themes';
import { useEffect, useRef } from 'react';
import type { StoredWorkbook } from '~/workbook/doc';
import { loadSheetFonts } from './fonts';
import type { EditorSession } from './session';

/** A workbook to look at, inside another page. */
export function SheetView({
  workbook,
  onReady
}: {
  workbook: StoredWorkbook;
  onReady: (session: EditorSession | null) => void;
}) {
  const container = useRef<HTMLDivElement>(null);
  const { resolvedTheme } = useTheme();
  const dark = useRef(false);
  const session = useRef<EditorSession | null>(null);
  dark.current = resolvedTheme === 'dark';

  useEffect(() => {
    if (import.meta.env.SSR || !container.current) return;
    let gone = false;
    const host = document.createElement('div');
    host.className = 'absolute inset-0';
    container.current.appendChild(host);
    void import('./session').then(async ({ EditorSession }) => {
      await loadSheetFonts();
      if (gone) return;
      session.current = new EditorSession({
        container: host,
        doc: workbook.doc,
        dark: dark.current,
        compact: window.matchMedia('(max-width: 767px)').matches,
        readOnly: true,
        original: () => workbook.original,
        onChange: () => {},
        onNotice: () => {},
        onUpdate: () => {}
      });
      onReady(session.current);
    });
    return () => {
      gone = true;
      onReady(null);
      session.current?.dispose();
      session.current = null;
      host.remove();
    };
  }, [workbook, onReady]);

  useEffect(
    () => session.current?.setDark(resolvedTheme === 'dark'),
    [resolvedTheme]
  );

  return (
    <div ref={container} className='quadrille-editor absolute inset-0' />
  );
}
