import { cellStyle, plainValue } from '~/xlsx/cells';
import { showValue } from '~/xlsx/display';
import { anchorBox } from '~/xlsx/geometry';
import {
  mapIndex,
  mapRange,
  refRange,
  tokenize,
  type Range,
  type StructuralOp
} from '~/xlsx/refs';
import {
  RESOURCE,
  type Anchor,
  type Chart,
  type ChartSeries,
  type FileReport,
  type Snapshot
} from '~/xlsx/types';

/** Pictures of charts have this in front of their ID; they're never written. */
export const CHART_PREFIX = 'qd-';
export const CHART_COMPONENT = 'quadrille-chart';

type Drawings = Record<
  string,
  { data: Record<string, unknown>; order: string[] }
>;

function moveAnchor(anchor: Anchor, op: StructuralOp): Anchor {
  const at = op.axis === 'row' ? anchor.row : anchor.column;
  const next = mapIndex(at, op);
  const index = next ?? op.at;
  const offset = next === null ? 0 : undefined;
  return op.axis === 'row'
    ? { ...anchor, row: index, rowOffset: offset ?? anchor.rowOffset }
    : { ...anchor, column: index, columnOffset: offset ?? anchor.columnOffset };
}

/** Puts a locked picture of each chart on its sheet. */
export function addChartPictures(
  snapshot: Snapshot,
  charts: Chart[],
  ops: StructuralOp[]
): void {
  const entry = snapshot.resources?.find((r) => r.name === RESOURCE.drawings);
  const drawings: Drawings = entry ? JSON.parse(entry.data) : {};
  removePictures(drawings);
  for (const chart of charts) {
    const sheet = snapshot.sheets[chart.sheetId];
    if (!sheet) continue;
    let { from, to } = chart;
    for (const op of ops)
      if (op.sheet === chart.sheetId) {
        from = moveAnchor(from, op);
        to = moveAnchor(to, op);
      }
    const id = CHART_PREFIX + chart.id;
    const target = (drawings[chart.sheetId] ??= { data: {}, order: [] });
    target.data[id] = {
      unitId: snapshot.id,
      subUnitId: chart.sheetId,
      drawingId: id,
      drawingType: 8,
      componentKey: CHART_COMPONENT,
      transform: anchorBox(sheet, from, to),
      sheetTransform: { from, to },
      axisAlignSheetTransform: { from, to },
      data: { chartId: chart.id },
      allowTransform: false
    };
    target.order.push(id);
  }
  snapshot.resources = [
    ...(snapshot.resources ?? []).filter((r) => r.name !== RESOURCE.drawings),
    { name: RESOURCE.drawings, data: JSON.stringify(drawings) }
  ];
}

function removePictures(drawings: Drawings): void {
  for (const sheet of Object.values(drawings)) {
    if (!sheet?.data) continue;
    for (const id of Object.keys(sheet.data))
      if (id.startsWith(CHART_PREFIX)) delete sheet.data[id];
    sheet.order = (sheet.order ?? []).filter(
      (id) => !id.startsWith(CHART_PREFIX)
    );
  }
}

export function removeChartPictures(snapshot: Snapshot): void {
  const entry = snapshot.resources?.find((r) => r.name === RESOURCE.drawings);
  if (!entry?.data.includes(CHART_PREFIX)) return;
  const drawings = JSON.parse(entry.data) as Drawings;
  removePictures(drawings);
  entry.data = JSON.stringify(drawings);
}

/** Where a range from the opened file is now. */
export function currentRange(
  ref: string,
  report: Pick<FileReport, 'sheets'>,
  ops: StructuralOp[]
): { sheetId: string; range: Range } | null {
  const token = tokenize(ref).find((t) => t.kind === 'ref');
  if (!token || token.kind !== 'ref' || !token.sheet) return null;
  const sheetId = report.sheets.find(
    (s) => s.name.toLowerCase() === token.sheet!.toLowerCase()
  )?.id;
  if (!sheetId) return null;
  let range: Range | null = refRange(token);
  for (const op of ops)
    if (op.sheet === sheetId && range) range = mapRange(range, op);
  return range && { sheetId, range };
}

/** A chart's series with the numbers its cells hold now. */
export function currentSeries(
  chart: Chart,
  snapshot: Pick<Snapshot, 'sheets' | 'styles'>,
  report: Pick<FileReport, 'sheets'>,
  ops: StructuralOp[]
): ChartSeries[] {
  const read = (ref: string | undefined) => {
    const place = ref ? currentRange(ref, report, ops) : null;
    const sheet = place && snapshot.sheets[place.sheetId];
    if (!sheet) return null;
    const { startRow, endRow, startColumn, endColumn } = place.range;
    if ((endRow - startRow + 1) * (endColumn - startColumn + 1) > 5000)
      return null;
    const cells = [];
    for (let r = startRow; r <= endRow; r++) {
      if (sheet.rowData?.[r]?.hd) continue;
      for (let c = startColumn; c <= endColumn; c++) {
        const cell = sheet.cellData[r]?.[c];
        cells.push({
          value: plainValue(cell),
          text: showValue(
            plainValue(cell),
            cellStyle(cell, snapshot as Snapshot)
          )
        });
      }
    }
    return cells;
  };
  return chart.series.map((series) => {
    const values = read(series.valuesRef);
    const labels = read(series.labelsRef);
    return {
      ...series,
      values:
        values?.map(({ value }) =>
          value.type === 'n' ? Number(value.value) : null
        ) ?? series.values,
      labels: labels?.map((l) => l.text) ?? series.labels
    };
  });
}
