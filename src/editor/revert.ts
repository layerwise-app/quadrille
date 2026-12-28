import { openFile } from '~/files/client';
import { cellStyle } from '~/xlsx/cells';
import {
  applyOpToFormula,
  mapIndex,
  renameSheetInFormula,
  type StructuralOp
} from '~/xlsx/refs';
import {
  RESOURCE,
  writeResource,
  type Cell,
  type Change,
  type Snapshot
} from '~/xlsx/types';
import type { WorkbookDoc } from '~/workbook/doc';
import { inverseOf } from './ops';
import type { EditorSession } from './session';

/**
 * Lets `first` happen after `second`, or returns null when 1 touches the
 * other's rows or columns.
 */
export function swapOps(
  first: StructuralOp,
  second: StructuralOp
): [second: StructuralOp, first: StructuralOp] | null {
  if (first.sheet !== second.sheet || first.axis !== second.axis)
    return [second, first];
  if (first.type === 'move' || second.type === 'move') return null;
  const p = first.at;
  const n = first.count;
  const q = second.at;
  const m = second.count;
  const grow = second.type === 'insert' ? m : -m;
  if (second.type === 'insert' ? q <= p : q + m <= p)
    return [second, { ...first, at: p + grow }];
  if (first.type === 'insert')
    return q >= p + n ? [{ ...second, at: q - n }, first] : null;
  return q >= p ? [{ ...second, at: q + n }, first] : null;
}

/** Moves 1 change to the end of the list. */
export function changeLast(
  ops: StructuralOp[],
  index: number
): StructuralOp[] | null {
  const list = [...ops];
  for (let i = index; i < list.length - 1; i++) {
    const swapped = swapOps(list[i]!, list[i + 1]!);
    if (!swapped) return null;
    [list[i], list[i + 1]] = swapped;
  }
  return list;
}

async function openOriginal(session: EditorSession): Promise<Snapshot | null> {
  const bytes = session.original;
  return bytes ? (await openFile(bytes, 'original.xlsx')).snapshot : null;
}

/** A formula from the opened file, as it has to read in the workbook now. */
function currentFormula(
  formula: string,
  sheetId: string,
  base: Snapshot,
  now: Snapshot,
  ops: StructuralOp[]
): string {
  let text = formula;
  for (const op of ops)
    text = applyOpToFormula(
      text,
      base.sheets[sheetId]!.name,
      base.sheets[op.sheet]?.name ?? '',
      op
    );
  for (const sheet of Object.values(base.sheets)) {
    const name = now.sheets[sheet.id]?.name;
    if (name && name !== sheet.name)
      text = renameSheetInFormula(text, sheet.name, name);
  }
  return text;
}

const place = (index: number, ops: StructuralOp[], axis: 'row' | 'column') =>
  ops.reduce<number | null>(
    (at, op) => (at === null || op.axis !== axis ? at : mapIndex(at, op)),
    index
  );

async function revertStructure(
  session: EditorSession,
  index: number
): Promise<string | null> {
  const ordered = changeLast(session.operations, index);
  if (!ordered)
    return 'A later change to rows or columns depends on this one. Put that one back first.';
  const op = ordered.at(-1)!;
  const back = inverseOf(op);
  const sheet = session.workbook.getSheetBySheetId(op.sheet);
  if (!sheet) return 'That sheet was removed. Put the sheet back first.';
  const before = session.operations;
  session.operations = ordered;
  const row = op.axis === 'row';
  if (back.type !== 'move') {
    await session.changeRows(back);
  } else {
    const span = row
      ? sheet.getRange(back.at, 0, back.count, 1)
      : sheet.getRange(0, back.at, 1, back.count);
    if (row) sheet.moveRows(span, back.to!);
    else sheet.moveColumns(span, back.to!);
  }
  if (session.operations.length !== ordered.length - 1) {
    // A guard stopped it and already said why.
    if (session.operations === ordered) session.operations = before;
    return null;
  }
  if (back.type !== 'insert') return null;

  const base = await openOriginal(session);
  const source = base?.sheets[op.sheet];
  if (!base || !source) return null;
  const ops = session.operations.filter((o) => o.sheet === op.sheet);
  const values: Record<number, Record<number, Cell>> = {};
  for (const [r, cells] of Object.entries(source.cellData)) {
    const toRow = place(Number(r), ops, 'row');
    if (toRow === null) continue;
    if (row && (toRow < back.at || toRow >= back.at + back.count)) continue;
    for (const [c, cell] of Object.entries(cells)) {
      const toColumn = place(Number(c), ops, 'column');
      if (toColumn === null || !cell) continue;
      if (!row && (toColumn < back.at || toColumn >= back.at + back.count))
        continue;
      (values[toRow] ??= {})[toColumn] = {
        ...cell,
        s: cellStyle(cell, base) ?? null,
        ...(cell.f && {
          f: currentFormula(
            cell.f,
            op.sheet,
            base,
            session.live,
            session.operations
          )
        })
      };
    }
  }
  if (Object.keys(values).length)
    await session.run('sheet.command.set-range-values', {
      unitId: session.workbook.getId(),
      subUnitId: op.sheet,
      value: values
    });
  const sizes = row ? source.rowData : source.columnData;
  for (const [i, info] of Object.entries(sizes ?? {})) {
    const at = place(Number(i), ops, op.axis);
    if (at === null || at < back.at || at >= back.at + back.count) continue;
    if (row && 'h' in info && info.h) sheet.setRowHeight(at, info.h);
    if (!row && 'w' in info && info.w) sheet.setColumnWidth(at, info.w);
  }
  return null;
}

async function restoreSheet(
  session: EditorSession,
  sheetId: string
): Promise<WorkbookDoc | string> {
  const base = await openOriginal(session);
  const source = base?.sheets[sheetId];
  if (!base || !source) return 'The original file isn’t available.';
  const doc = session.save();
  const { snapshot } = doc;
  const taken = new Set(
    Object.values(snapshot.sheets).map((s) => s.name.toLowerCase())
  );
  if (taken.has(source.name.toLowerCase()))
    return `Another sheet is called “${source.name}” now. Rename it first.`;
  for (const [id, style] of Object.entries(base.styles))
    snapshot.styles[`qd-${id}`] ??= style;
  const others = doc.ops.filter((op) => op.sheet !== sheetId);
  for (const row of Object.values(source.cellData))
    for (const cell of Object.values(row)) {
      if (typeof cell?.s === 'string') cell.s = `qd-${cell.s}`;
      if (cell?.f)
        cell.f = currentFormula(cell.f, sheetId, base, snapshot, others);
    }
  for (const info of [
    ...Object.values(source.rowData ?? {}),
    ...Object.values(source.columnData ?? {})
  ])
    if (typeof info.s === 'string') info.s = `qd-${info.s}`;
  snapshot.sheets[sheetId] = source;
  const next = base.sheetOrder
    .slice(base.sheetOrder.indexOf(sheetId) + 1)
    .find((id) => snapshot.sheetOrder.includes(id));
  const order = snapshot.sheetOrder.filter((id) => id !== sheetId);
  order.splice(next ? order.indexOf(next) : order.length, 0, sheetId);
  snapshot.sheetOrder = order;
  for (const name of Object.values(RESOURCE)) {
    if (name === RESOURCE.names) continue;
    const from = base.resources?.find((r) => r.name === name);
    const value = from && JSON.parse(from.data)[sheetId];
    if (value) setResource(snapshot, name, sheetId, value);
  }
  return { ...doc, ops: others, activeSheet: sheetId };
}

function setResource(
  snapshot: Snapshot,
  name: string,
  sheetId: string,
  value: unknown
): void {
  const entry = snapshot.resources?.find((r) => r.name === name);
  const data = entry?.data ? JSON.parse(entry.data) : {};
  if (value === null || value === undefined) delete data[sheetId];
  else data[sheetId] = value;
  writeResource(snapshot, name, data);
}

/**
 * Puts 1 change back. Returns the workbook to show when it had to be rebuilt,
 * a sentence when it can't be done, or null when it's done.
 */
export async function revertChange(
  session: EditorSession,
  change: Change
): Promise<WorkbookDoc | string | null> {
  const { revert, sheetId } = change;
  if (!revert) return 'This change can’t be put back by itself.';
  if (revert.type === 'structure') return revertStructure(session, revert.index);
  if (revert.type === 'restoreSheet') return restoreSheet(session, sheetId);
  const unitId = session.workbook.getId();
  const target = { unitId, subUnitId: sheetId };
  const sheet = session.workbook.getSheetBySheetId(sheetId);

  if (revert.type === 'cell' && sheet) {
    const { row, column, cell } = revert;
    const value: Cell = cell
      ? { v: null, t: null, f: null, si: null, p: null, ...cell }
      : { v: null, t: null, f: null, si: null, p: null, s: null };
    await session.run('sheet.command.set-range-values', {
      ...target,
      value: { [row]: { [column]: value } }
    });
    return null;
  }
  if (revert.type === 'style' && sheet) {
    const value: Record<number, Record<number, Cell>> = {};
    for (const { row, column, style } of revert.cells)
      (value[row] ??= {})[column] = { s: { ...CLEAR, ...style } };
    await session.run('sheet.command.set-range-values', { ...target, value });
    return null;
  }
  if (sheet)
    switch (revert.type) {
      case 'columnWidth':
        sheet.setColumnWidth(revert.column, revert.width);
        return null;
      case 'rowHeight':
        if (revert.auto) sheet.setRowAutoHeight(revert.row, 1);
        else sheet.setRowHeight(revert.row, revert.height);
        return null;
      case 'hiddenColumn':
        if (revert.hidden) sheet.hideColumns(revert.column, 1);
        else sheet.showColumns(revert.column, 1);
        return null;
      case 'hiddenRow':
        if (revert.hidden) sheet.hideRows(revert.row, 1);
        else sheet.showRows(revert.row, 1);
        return null;
      case 'rename':
        sheet.setName(revert.name);
        return null;
      case 'removeSheet':
        session.workbook.deleteSheet(sheet);
        return null;
      case 'merge': {
        const { startRow, endRow, startColumn, endColumn } = revert.range;
        const range = sheet.getRange(
          startRow,
          startColumn,
          endRow - startRow + 1,
          endColumn - startColumn + 1
        );
        if (revert.merged) range.merge();
        else range.breakApart();
        return null;
      }
      default:
    }

  // The rest is put back in a copy, which is then shown.
  const doc = session.save();
  const { snapshot } = doc;
  const data = snapshot.sheets[sheetId];
  switch (revert.type) {
    case 'note': {
      const entry = snapshot.resources?.find((r) => r.name === RESOURCE.notes);
      const notes = entry?.data ? JSON.parse(entry.data) : {};
      const rows = (notes[sheetId] ??= {});
      const row = (rows[revert.row] ??= {});
      if (revert.note) row[revert.column] = revert.note;
      else delete row[revert.column];
      writeResource(snapshot, RESOURCE.notes, notes);
      return doc;
    }
    case 'freeze':
      if (data)
        data.freeze = {
          xSplit: revert.columns,
          ySplit: revert.rows,
          startRow: revert.rows || -1,
          startColumn: revert.columns || -1
        };
      return doc;
    case 'tabColor':
      if (data) data.tabColor = revert.color;
      return doc;
    case 'hiddenSheet':
      if (data) data.hidden = revert.hidden ? 1 : 0;
      return doc;
    case 'gridlines':
      if (data) data.showGridlines = revert.shown ? 1 : 0;
      return doc;
    case 'order': {
      const known = revert.order.filter((id) => snapshot.sheets[id]);
      const rest = snapshot.sheetOrder.filter((id) => !known.includes(id));
      snapshot.sheetOrder = [...known, ...rest];
      return doc;
    }
    case 'resource':
      setResource(snapshot, revert.name, sheetId, revert.value);
      return doc;
    case 'definedName': {
      const entry = snapshot.resources?.find((r) => r.name === RESOURCE.names);
      const names = (entry?.data ? JSON.parse(entry.data) : {}) as Record<
        string,
        { name: string }
      >;
      for (const [id, name] of Object.entries(names))
        if (name.name.toLowerCase() === revert.name.toLowerCase())
          delete names[id];
      if (revert.value) names[revert.value.id] = revert.value;
      writeResource(snapshot, RESOURCE.names, names);
      return doc;
    }
    default:
      return 'That sheet was removed. Put the sheet back first.';
  }
}

/** Style parts are merged when set, so the missing ones are cleared here. */
const CLEAR = {
  ff: null,
  bl: 0,
  it: 0,
  cl: null,
  bg: null,
  bd: null,
  ht: null,
  vt: null,
  tb: null,
  n: null
};
