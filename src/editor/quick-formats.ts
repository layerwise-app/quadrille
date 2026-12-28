import { FormulaDataModel, FormulaResultStatus, IDefinedNamesService } from '@univerjs/engine-formula';
import {
  ConditionalFormattingFormulaService,
  ConditionalFormattingRuleModel
} from '@univerjs/preset-sheets-conditional-formatting';
import { ObjectMatrix, type Workbook } from '@univerjs/presets';
import { FormulaError, quickValue, type Value } from '~/xlsx/quick-formula';
import type { Range } from '~/xlsx/refs';
import type { Cell } from '~/xlsx/types';
import type { Univer } from './mount';

const ERRORS = /^#(?:N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!)$/;

function cellValue(cell: Cell | null | undefined): Value {
  if (!cell) return null;
  if (cell.p) return cell.p.body?.dataStream.replace(/\r\n$/, '') ?? null;
  const { v, t } = cell;
  if (v === null || v === undefined) return null;
  if (t === 3) return v === true || v === 1 || v === 'TRUE';
  return typeof v === 'string' && ERRORS.test(v) ? new FormulaError(v) : v;
}

type Tables = {
  name: string;
  sheetId: string;
  range: Range;
  header: boolean;
  totals: boolean;
  columns: { displayName: string }[];
}[];

/**
 * Univer colors nothing for a rule with a formula until its worker has
 * calculated the workbook. Until then, and while it calculates again, the
 * rule is worked out here from the values in the cells.
 */
export function formatAtOnce(
  univer: Univer['univer'],
  workbook: () => Workbook,
  tables: () => Tables
): void {
  const injector = univer.__getInjector();
  const service = injector.get(ConditionalFormattingFormulaService);
  const rules = injector.get(ConditionalFormattingRuleModel);
  const names = injector.get(IDefinedNamesService);
  const formulas = injector.get(FormulaDataModel);
  const quick = (
    unitId: string,
    sheetId: string,
    cfId: string,
    formula: string,
    down: number,
    right: number
  ): Value | undefined => {
    const ranges = rules.getRule(unitId, sheetId, cfId)?.ranges;
    if (!ranges?.length) return undefined;
    const [first] = [...ranges].sort(
      (a, b) => a.startRow - b.startRow || a.startColumn - b.startColumn
    );
    const sheetOf = (name: string | undefined) =>
      name === undefined
        ? workbook().getSheetBySheetId(sheetId)
        : workbook()
            .getSheets()
            .find((s) => s.getName().toLowerCase() === name.toLowerCase());
    return quickValue(
      formula,
      {
        value: (name, row, column) => {
          const sheet = sheetOf(name);
          const own = cellValue(sheet?.getCellRaw(row, column) as Cell | null | undefined);
          if (own !== null || !sheet) return own;
          // An array formula fills the empty cells around it.
          const spilled = formulas.getArrayFormulaCellData()[unitId]?.[sheet.getSheetId()];
          return cellValue(spilled?.[row]?.[column] as Cell | null | undefined);
        },
        size: (name) => {
          const sheet = sheetOf(name);
          return sheet ? { rows: sheet.getRowCount(), columns: sheet.getColumnCount() } : null;
        },
        name: (name) =>
          names.getValueByName(unitId, name, sheetId)?.formulaOrRefString ?? undefined,
        column: (name, column) => {
          const table = tables().find((t) => t.name.toLowerCase() === name.toLowerCase());
          const index =
            table?.columns.findIndex(
              (c) => c.displayName.toLowerCase() === column.toLowerCase()
            ) ?? -1;
          const sheet = table && workbook().getSheetBySheetId(table.sheetId)?.getName();
          if (!table || !sheet || index < 0) return undefined;
          const { startRow, endRow, startColumn } = table.range;
          const at = startColumn + index;
          return {
            sheet,
            range: {
              startRow: startRow + (table.header ? 1 : 0),
              endRow: endRow - (table.totals ? 1 : 0),
              startColumn: at,
              endColumn: at
            }
          };
        }
      },
      { row: first!.startRow, column: first!.startColumn, down, right }
    );
  };

  const one = service.getFormulaResultWithCoords.bind(service);
  service.getFormulaResultWithCoords = (unitId, sheetId, cfId, formula, down = 0, right = 0) => {
    const known = one(unitId, sheetId, cfId, formula, down, right);
    if (known.status === FormulaResultStatus.SUCCESS) return known;
    const value = quick(unitId, sheetId, cfId, formula, down, right);
    if (value === undefined || value instanceof FormulaError) return known;
    return { status: FormulaResultStatus.SUCCESS, result: value ?? 0 };
  };

  // Univer asks for all results first, and then for each cell's as above.
  const all = service.getFormulaMatrix.bind(service);
  service.getFormulaMatrix = (unitId, sheetId, cfId, formula) => {
    const known = all(unitId, sheetId, cfId, formula);
    if (
      known.status === FormulaResultStatus.SUCCESS ||
      quick(unitId, sheetId, cfId, formula, 0, 0) === undefined
    )
      return known;
    return { status: FormulaResultStatus.SUCCESS, result: new ObjectMatrix() };
  };
}
