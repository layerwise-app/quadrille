import { useMemo, type CSSProperties, type ReactNode } from 'react';
import { cellLink, cellStyle, filteredRows, plainValue } from '~/xlsx/cells';
import { showValue } from '~/xlsx/display';
import { columnWidth, rowHeight } from '~/xlsx/geometry';
import type { Range } from '~/xlsx/refs';
import { safeUrl } from '~/xlsx/links';
import { drawnTable, overTable, tableCellLooks, tableLooksOf } from '~/xlsx/table-styles';
import {
  readResource,
  RESOURCE,
  type BorderSide,
  type CellStyle,
  type Snapshot,
  type Tables
} from '~/xlsx/types';

const LINE = ['', '1px solid', '1px solid', '1px dotted', '1px dashed', '1px dashed', '1px dashed', '3px double', '2px solid', '2px dashed', '2px dashed', '2px dashed', '2px dashed', '3px solid'];

const side = (b: BorderSide | null | undefined) =>
  b?.s ? `${LINE[b.s] || '1px solid'} ${b.cl?.rgb ?? '#000'}` : undefined;

function look(style: CellStyle | undefined, type: string): CSSProperties {
  if (!style) return { textAlign: type === 'n' ? 'right' : undefined };
  return {
    fontFamily: style.ff ?? undefined,
    fontSize: style.fs ? `${style.fs}pt` : undefined,
    fontWeight: style.bl ? 700 : undefined,
    fontStyle: style.it ? 'italic' : undefined,
    textDecoration:
      [style.ul?.s && 'underline', style.st?.s && 'line-through']
        .filter(Boolean)
        .join(' ') || undefined,
    color: style.cl?.rgb ?? undefined,
    background: style.bg?.rgb ?? undefined,
    textAlign:
      style.ht === 2
        ? 'center'
        : style.ht === 3
          ? 'right'
          : style.ht === 1
            ? 'left'
            : type === 'n'
              ? 'right'
              : type === 'b'
                ? 'center'
                : undefined,
    verticalAlign: style.vt === 1 ? 'top' : style.vt === 2 ? 'middle' : 'bottom',
    whiteSpace: style.tb === 3 ? 'pre-wrap' : 'nowrap',
    borderTop: side(style.bd?.t),
    borderRight: side(style.bd?.r),
    borderBottom: side(style.bd?.b),
    borderLeft: side(style.bd?.l)
  };
}

const MAX_ROWS = 5000;

/** The part of a sheet that has content or a fill. */
export function usedRange(snapshot: Snapshot, sheetId: string): Range | null {
  const sheet = snapshot.sheets[sheetId];
  if (!sheet) return null;
  let endRow = -1;
  let endColumn = -1;
  for (const [r, row] of Object.entries(sheet.cellData))
    for (const [c, cell] of Object.entries(row)) {
      const style = cellStyle(cell, snapshot);
      if (plainValue(cell).type === '' && !style?.bg?.rgb && !side(style?.bd?.b))
        continue;
      endRow = Math.max(endRow, Number(r));
      endColumn = Math.max(endColumn, Number(c));
    }
  for (const { range } of readResource<Tables>(snapshot, RESOURCE.tables)[sheetId]?.tables ?? []) {
    endRow = Math.max(endRow, range.endRow);
    endColumn = Math.max(endColumn, range.endColumn);
  }
  return endRow < 0
    ? null
    : { startRow: 0, startColumn: 0, endRow, endColumn };
}

/** A sheet as a plain table, for print. */
export function SheetTable({
  snapshot,
  sheetId
}: {
  snapshot: Snapshot;
  sheetId: string;
}): ReactNode {
  const rows = useMemo(() => {
    const sheet = snapshot.sheets[sheetId]!;
    const range = usedRange(snapshot, sheetId);
    if (!range) return null;
    const filtered = filteredRows(snapshot, sheetId);
    const isRowShown = (r: number) => !sheet.rowData?.[r]?.hd && !filtered.has(r);
    const isColumnShown = (c: number) => !sheet.columnData?.[c]?.hd;
    const looks = tableLooksOf(snapshot);
    const tables = (
      readResource<Tables>(snapshot, RESOURCE.tables)[sheetId]?.tables ?? []
    ).flatMap((table) => {
      const drawn = drawnTable(table, looks, { isRowShown, isColumnShown });
      return drawn ? [tableCellLooks(drawn)] : [];
    });
    const normal = typeof sheet.defaultStyle === 'object' ? sheet.defaultStyle : null;
    /** The cell's own look over its table's */
    const styleAt = (r: number, c: number) => {
      const own = cellStyle(sheet.cellData[r]?.[c], snapshot);
      for (const table of tables) {
        const look = table(r, c);
        if (look) return overTable(own, look, normal ?? undefined);
      }
      return own;
    };
    const covered = new Set<string>();
    const spans = new Map<string, { rows: number; columns: number }>();
    for (const m of sheet.mergeData ?? []) {
      let height = 0;
      let width = 0;
      for (let r = m.startRow; r <= m.endRow; r++)
        if (isRowShown(r)) height++;
      for (let c = m.startColumn; c <= m.endColumn; c++)
        if (isColumnShown(c)) width++;
      spans.set(`${m.startRow}:${m.startColumn}`, { rows: height, columns: width });
      for (let r = m.startRow; r <= Math.min(m.endRow, range.endRow); r++)
        for (let c = m.startColumn; c <= Math.min(m.endColumn, range.endColumn); c++)
          if (r !== m.startRow || c !== m.startColumn) covered.add(`${r}:${c}`);
    }
    const columns: number[] = [];
    for (let c = 0; c <= range.endColumn; c++)
      if (isColumnShown(c)) columns.push(c);
    const lines: number[] = [];
    for (let r = 0; r <= range.endRow && lines.length < MAX_ROWS; r++)
      if (isRowShown(r)) lines.push(r);
    return { sheet, covered, spans, columns, lines, styleAt };
  }, [snapshot, sheetId]);
  if (!rows) return <p>This sheet is empty.</p>;
  const { sheet, covered, spans, columns, lines, styleAt } = rows;
  const width = columns.reduce((sum, c) => sum + columnWidth(sheet, c), 0);
  return (
    <table
      className='border-collapse text-[11pt] leading-tight'
      style={{ width, tableLayout: 'fixed', fontFamily: 'Calibri' }}
    >
      <colgroup>
        {columns.map((c) => (
          <col key={c} style={{ width: columnWidth(sheet, c) }} />
        ))}
      </colgroup>
      <tbody>
        {lines.map((r) => (
          <tr key={r} style={{ height: rowHeight(sheet, r) }}>
            {columns.map((c, i) => {
              const key = `${r}:${c}`;
              if (covered.has(key)) return null;
              const cell = sheet.cellData[r]?.[c];
              const value = plainValue(cell);
              const style = styleAt(r, c);
              const span = spans.get(key);
              const text = showValue(value, style);
              const link = cellLink(cell);
              const looks = look(style, value.type);
              // Text runs over empty cells beside it, as in the sheet.
              const empty = (column: number | undefined) =>
                column !== undefined &&
                plainValue(sheet.cellData[r]?.[column]).type === '';
              const isText = value.type === 's' && !span && style?.tb !== 3;
              const runsLeft =
                isText && looks.textAlign === 'right' && empty(columns[i - 1]);
              const runs =
                isText && looks.textAlign !== 'right' && empty(columns[i + 1]);
              const content =
                link && safeUrl(link) && /^(https?:|mailto:)/i.test(link) ? (
                  <a href={link}>{text}</a>
                ) : (
                  text
                );
              return (
                <td
                  key={c}
                  rowSpan={span?.rows}
                  colSpan={span?.columns}
                  className='px-[3px] py-0'
                  style={{
                    ...looks,
                    overflow: runs || runsLeft ? 'visible' : 'hidden'
                  }}
                >
                  {runsLeft ? (
                    <span className='flex justify-end'>
                      <span className='shrink-0'>{content}</span>
                    </span>
                  ) : (
                    content
                  )}
                </td>
              );
            })}
          </tr>
        ))}
      </tbody>
    </table>
  );
}
