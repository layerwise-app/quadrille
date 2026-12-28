import type { Range, StructuralOp } from '~/xlsx/refs';

type SheetParams = {
  subUnitId: string;
  range?: Range;
  sourceRange?: Range;
  targetRange?: Range;
};

/** The row or column change an editor mutation makes, or null for others. */
export function opFromMutation(
  id: string,
  params: unknown
): StructuralOp | null {
  const { subUnitId: sheet, range, sourceRange, targetRange } =
    (params ?? {}) as SheetParams;
  const span = (r: Range, axis: 'row' | 'column') =>
    axis === 'row'
      ? { at: r.startRow, count: r.endRow - r.startRow + 1 }
      : { at: r.startColumn, count: r.endColumn - r.startColumn + 1 };
  switch (id) {
    case 'sheet.mutation.insert-row':
      return { type: 'insert', axis: 'row', sheet, ...span(range!, 'row') };
    case 'sheet.mutation.insert-col':
      return {
        type: 'insert',
        axis: 'column',
        sheet,
        ...span(range!, 'column')
      };
    case 'sheet.mutation.remove-rows':
      return { type: 'remove', axis: 'row', sheet, ...span(range!, 'row') };
    case 'sheet.mutation.remove-col':
      return {
        type: 'remove',
        axis: 'column',
        sheet,
        ...span(range!, 'column')
      };
    case 'sheet.mutation.move-rows':
      return {
        type: 'move',
        axis: 'row',
        sheet,
        ...span(sourceRange!, 'row'),
        to: targetRange!.startRow
      };
    case 'sheet.mutation.move-columns':
      return {
        type: 'move',
        axis: 'column',
        sheet,
        ...span(sourceRange!, 'column'),
        to: targetRange!.startColumn
      };
    default:
      return null;
  }
}

export function inverseOf(op: StructuralOp): StructuralOp {
  if (op.type === 'insert') return { ...op, type: 'remove' };
  if (op.type === 'remove') return { ...op, type: 'insert' };
  const to = op.to!;
  return to > op.at
    ? { ...op, at: to - op.count, to: op.at }
    : { ...op, at: to, to: op.at + op.count };
}

const sameOp = (a: StructuralOp, b: StructuralOp) =>
  a.type === b.type &&
  a.axis === b.axis &&
  a.sheet === b.sheet &&
  a.at === b.at &&
  a.count === b.count &&
  a.to === b.to;

/**
 * Adds a change to the list. An undo cancels the change it undoes, so a row
 * that was deleted and brought back is the row from the file again.
 */
export function addOp(ops: StructuralOp[], op: StructuralOp): StructuralOp[] {
  if (op.type === 'move' && (op.to === op.at || op.to === op.at + op.count))
    return ops;
  for (let i = ops.length - 1; i >= 0; i--) {
    // Changes to other sheets don't affect these positions.
    if (ops[i]!.sheet !== op.sheet) continue;
    if (sameOp(inverseOf(ops[i]!), op))
      return [...ops.slice(0, i), ...ops.slice(i + 1)];
    break;
  }
  return [...ops, op];
}
