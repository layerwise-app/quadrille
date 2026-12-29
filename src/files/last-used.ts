/** Where somebody was in a workbook */
export type View = {
  sheetId: string;
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
  /** The first row and column in view */
  top: number;
  left: number;
};
type LastUsed = {
  /** Empty after the workbook was removed, so nothing takes its place */
  id: string;
  view?: View | null;
};

/** A key in localStorage. The page reads it before the app has loaded. */
export const LAST_USED = 'quadrille-last';

/** The workbook this browser used last; null when it never kept track */
export function lastUsed(): LastUsed | null {
  try {
    const found = JSON.parse(localStorage.getItem(LAST_USED) ?? 'null') as LastUsed | null;
    return typeof found?.id === 'string' ? found : null;
  } catch {
    return null;
  }
}

export function setLastUsed(last: LastUsed): void {
  try {
    localStorage.setItem(LAST_USED, JSON.stringify(last));
  } catch {
    // Without storage, the next visit starts with an empty workbook.
  }
}

/** After a workbook was removed, the next visit starts with an empty one. */
export function forgetUsed(id: string): void {
  if (lastUsed()?.id === id) setLastUsed({ id: '' });
}
