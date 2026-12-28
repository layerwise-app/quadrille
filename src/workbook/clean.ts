import { safeUrl } from '~/xlsx/links';
import type { Cell, Snapshot } from '~/xlsx/types';
import type { WorkbookDoc } from './doc';

const TAG = /<\/?[a-z!][^<>]*>/i;

/**
 * A name as 1 plain line: no markup, no control characters, and none of the
 * characters that turn the reading direction around.
 */
export function cleanName(text: string, max = 120): string {
  let clean = text.normalize('NFC');
  // Again, because removing a tag can leave another one behind.
  for (let before = ''; before !== clean; ) {
    before = clean;
    clean = clean.replace(/<\/?[a-z!][^<>]*>/gi, '');
  }
  return clean
    .replace(/[\u0000-\u001f\u007f-\u009f\u2028\u2029]/g, ' ')
    .replace(/[\u200b\u200e\u200f\u202a-\u202e\u2066-\u2069\ufeff]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, max)
    .trim();
}

function cleanCell(cell: Cell): void {
  const body = cell.p?.body;
  if (body?.customRanges)
    body.customRanges = body.customRanges.filter(
      (r) => r.properties?.url === undefined || safeUrl(r.properties.url)
    );
  if (cell.p?.drawings && Object.keys(cell.p.drawings).length)
    cell.p.drawings = {};
}

/** Pictures come from the workbook itself, never from another server. */
function cleanDrawings(snapshot: Snapshot): void {
  const entry = snapshot.resources?.find((r) => r.name === 'SHEET_DRAWING_PLUGIN');
  if (!entry) return;
  const drawings = JSON.parse(entry.data) as Record<
    string,
    { data?: Record<string, { source?: string }>; order?: string[] }
  >;
  for (const sheet of Object.values(drawings))
    for (const [id, drawing] of Object.entries(sheet?.data ?? {}))
      if (
        drawing.source !== undefined &&
        !/^data:image\/(png|jpe?g|gif|bmp|webp);base64,/.test(drawing.source)
      ) {
        delete sheet.data![id];
        sheet.order = sheet.order?.filter((other) => other !== id);
      }
  entry.data = JSON.stringify(drawings);
}

/** Removes what could run or call home from a workbook somebody else saved. */
export function cleanDoc(doc: WorkbookDoc): WorkbookDoc {
  for (const sheet of Object.values(doc.snapshot.sheets)) {
    // Other names stay exactly as they are, because formulas use them.
    if (TAG.test(sheet.name)) sheet.name = cleanName(sheet.name, 31) || 'Sheet';
    for (const row of Object.values(sheet.cellData))
      for (const cell of Object.values(row)) if (cell?.p) cleanCell(cell);
  }
  cleanDrawings(doc.snapshot);
  if (doc.report)
    doc.report.links = doc.report.links.filter((l) => safeUrl(l.url));
  return doc;
}
