import { InterceptorEffectEnum } from '@univerjs/presets';
import {
  INTERCEPTOR_POINT,
  SheetInterceptorService
} from '@univerjs/preset-sheets-core';
import { TableManager } from '@univerjs/preset-sheets-table';
import {
  drawnTable,
  overTable,
  tableCellLooks,
  type TableCellLook,
  type TableLooks
} from '~/xlsx/table-styles';
import type { CellStyle, Table } from '~/xlsx/types';
import type { Univer } from './mount';

/** Says what a drawn style was made from, so that copies can be put back. */
const OWN = Symbol('own style');
type Drawn = CellStyle & { [OWN]?: string | CellStyle | null };
type Placed = {
  range: Table['range'];
  look: (row: number, column: number) => TableCellLook | undefined;
};

/**
 * Draws Excel's table styles under the cells' own formatting and under
 * conditional formats. Nothing is written into the cells.
 */
export class TableStyles {
  private placed = new Map<string, Placed[]>();
  private styles = new WeakMap<object, WeakMap<object, Drawn>>();
  private plain = {};

  constructor(
    private univer: Univer['univer'],
    private looks: () => TableLooks
  ) {}

  private attached = false;
  /** Univer has its sheet services once the first workbook is there. */
  attach(): void {
    if (this.attached) return;
    this.attached = true;
    this.univer
      .__getInjector()
      .get(SheetInterceptorService)
      .intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
        // The ID of Univer's own table look, which isn't copied to new rows.
        id: 'sheet.interceptor.range-theme-id',
        effect: InterceptorEffectEnum.Style,
        // Before conditional formats, which are drawn over it
        priority: 50,
        handler: (cell, context, next) => {
          const { row, col, subUnitId, unitId, worksheet, workbook } = context;
          const table = this.on(unitId, subUnitId, worksheet).find(
            ({ range }) =>
              row >= range.startRow &&
              row <= range.endRow &&
              col >= range.startColumn &&
              col <= range.endColumn
          );
          const look = table?.look(row, col);
          if (!look) return next(cell);
          const styles = workbook.getStyles();
          const s =
            cell?.s ??
            worksheet.getRowStyle(row) ??
            worksheet.getColumnStyle(col);
          const own = (typeof s === 'string' ? styles.get(s) : s) as
            | CellStyle
            | null
            | undefined;
          const normal = worksheet.getDefaultCellStyleInternal() as CellStyle;
          return next({
            ...cell,
            s: this.over(own ?? undefined, cell?.s as Drawn, look, normal) as never
          });
        }
      });
  }

  /** Tables moved, or rows were hidden or shown. */
  forget(): void {
    this.placed.clear();
  }

  private over(
    own: CellStyle | undefined,
    s: string | CellStyle | null | undefined,
    look: TableCellLook,
    normal: CellStyle
  ): Drawn {
    const key = own ?? this.plain;
    let byLook = this.styles.get(key);
    if (!byLook) this.styles.set(key, (byLook = new WeakMap()));
    let drawn = byLook.get(look);
    if (!drawn) {
      drawn = overTable(own, look, normal) as Drawn;
      drawn[OWN] = s ?? null;
      byLook.set(look, drawn);
    }
    return drawn;
  }

  /** A table on a copied sheet has another ID and shows the same parts. */
  private copyFlags(
    unitId: string,
    table: { getId(): string; getTableStyleId(): string; getRange(): Table['range'] }
  ): void {
    const { flags } = this.looks();
    if (flags[table.getId()]) return;
    const { startRow, startColumn } = table.getRange();
    const manager = this.univer.__getInjector().get(TableManager);
    const twin = manager
      .getTableList(unitId)
      .find(
        (t) =>
          t.id !== table.getId() &&
          flags[t.id] &&
          t.range.startRow === startRow &&
          t.range.startColumn === startColumn &&
          manager.getTable(unitId, t.id)?.getTableStyleId() === table.getTableStyleId()
      );
    if (twin) flags[table.getId()] = { ...flags[twin.id]! };
  }

  private on(
    unitId: string,
    sheetId: string,
    sheet: {
      getRowVisible(row: number): boolean;
      getColVisible(column: number): boolean;
    }
  ): Placed[] {
    let list = this.placed.get(sheetId);
    if (!list) {
      list = [];
      // Asking whether a row is shown can lead back here.
      this.placed.set(sheetId, list);
      const tables = this.univer
        .__getInjector()
        .get(TableManager)
        .getTablesBySubunitId(unitId, sheetId);
      for (const table of tables) {
        const range = { ...table.getRange() } as Table['range'];
        this.copyFlags(unitId, table);
        const drawn = drawnTable(
          {
            id: table.getId(),
            range,
            options: {
              showHeader: table.isShowHeader(),
              showFooter: table.isShowFooter(),
              tableStyleId: table.getTableStyleId()
            }
          },
          this.looks(),
          {
            isRowShown: (row) => sheet.getRowVisible(row),
            isColumnShown: (column) => sheet.getColVisible(column)
          }
        );
        if (drawn) list.push({ range, look: tableCellLooks(drawn) });
      }
    }
    return list;
  }
}

/** Some commands copy a cell as it's drawn; this keeps what is its own. */
export function withoutTableLook<T extends { s?: unknown }>(cell: T): T {
  const s = cell.s as Drawn | null | undefined;
  if (s && typeof s === 'object' && OWN in s) cell.s = s[OWN];
  return cell;
}
