import { SheetsTableFilterButtonRenderController as Buttons } from '@univerjs/preset-sheets-table';
import { config } from '~/quadrille.config';
import type { CellStyle } from '~/xlsx/types';

type Shape = {
  _filterParams: { subUnitId: string; row: number; col: number };
  setShapeProps(props: {
    iconColor: string;
    hoverBackground: string;
    hoverIconColor: string;
  }): void;
};
type Controller = {
  _renderButtons(params: unknown): void;
  _tableFilterButtonShapes: Shape[];
  _context: {
    unit: {
      getSheetBySheetId(id: string): {
        getComposedCellStyle(row: number, column: number): CellStyle | null;
      } | null;
    };
  };
};

/**
 * Univer draws a table's filter arrows in white unless the table has one of
 * its own styles. Here they take the heading's own text and fill.
 */
export function matchTableButtons(): void {
  const proto = Buttons.prototype as unknown as Controller & { matched?: true };
  if (proto.matched) return;
  proto.matched = true;
  const render = proto._renderButtons;
  proto._renderButtons = function (this: Controller, params) {
    render.call(this, params);
    for (const shape of this._tableFilterButtonShapes) {
      const { subUnitId, row, col } = shape._filterParams;
      const style = this._context.unit
        .getSheetBySheetId(subUnitId)
        ?.getComposedCellStyle(row, col);
      const ink = style?.cl?.rgb ?? config.colors.light.ink;
      shape.setShapeProps({
        iconColor: ink,
        hoverBackground: ink,
        hoverIconColor: style?.bg?.rgb ?? '#ffffff'
      });
    }
  };
}
