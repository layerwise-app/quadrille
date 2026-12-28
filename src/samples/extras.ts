import type { WorkbookDoc } from '~/workbook/doc';
import { fingerprint, type Stamp } from '~/workbook/stamps';
import { parseCell, parseRange } from '~/xlsx/refs';

/** What a real .xlsx file can't hold: this app's own functions, and stamps. */
export type SampleExtras = {
  formulas: { sheet: string; ref: string; formula: string; value: string | number }[];
  stamps: {
    sheet: string;
    range: string;
    approverName: string;
    requestedBy: string;
    requestedAt: string;
    stampedBy?: string;
    stampedAt?: string;
    state: 'valid' | 'outdated' | 'waiting';
  }[];
};

const midday = (date: string) => new Date(`${date}T12:00:00`).getTime();

/**
 * Puts them back when a sample opens. A sample file that was replaced has
 * other values in these cells, so nothing is added to it.
 */
export async function applySampleExtras(
  id: string,
  doc: WorkbookDoc
): Promise<void> {
  const all = (await import('./extras.json')).default as unknown as Record<
    string,
    SampleExtras
  >;
  const extras = all[id];
  if (!extras) return;
  const { snapshot } = doc;
  const byName = new Map(Object.values(snapshot.sheets).map((s) => [s.name, s]));
  const cells = extras.formulas.map((entry) => {
    const [row, column] = parseCell(entry.ref);
    return { ...entry, cell: byName.get(entry.sheet)?.cellData[row]?.[column] };
  });
  if (
    cells.some(({ cell, value }) => !cell || cell.f || cell.v !== value) ||
    extras.stamps.some((s) => !byName.has(s.sheet))
  )
    return;
  for (const { cell, formula } of cells) cell!.f = formula;
  doc.stamps = extras.stamps.map((s): Stamp => {
    const sheetId = byName.get(s.sheet)!.id;
    const range = parseRange(s.range);
    return {
      id: crypto.randomUUID(),
      sheetId,
      range,
      approverId: null,
      approverName: s.approverName,
      requestedBy: s.requestedBy,
      requestedAt: midday(s.requestedAt),
      stampedBy: s.stampedBy ?? null,
      stampedAt: s.stampedAt ? midday(s.stampedAt) : null,
      fingerprint:
        s.state === 'waiting'
          ? null
          : s.state === 'valid'
            ? fingerprint(snapshot, sheetId, range)
            : 'changed since'
    };
  });
}
