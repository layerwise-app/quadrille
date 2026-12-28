import { DataValidatorRegistryService } from '@univerjs/preset-sheets-data-validation';
import type { UniverRenderingContext } from '@univerjs/preset-sheets-core';
import type { Univer } from './mount';

type CellInfo = {
  row: number;
  col: number;
  subUnitId: string;
  primaryWithCoord: {
    startX: number;
    startY: number;
    endX: number;
    endY: number;
    isMergedMainCell?: boolean;
    mergeInfo: { startX: number; startY: number; endX: number; endY: number };
  };
};
type ListRender = {
  drawWith: (ctx: UniverRenderingContext, info: CellInfo) => void;
  isHit: (at: { x: number; y: number }, info: CellInfo) => boolean;
  calcCellAutoHeight?: unknown;
  calcCellAutoWidth?: unknown;
};

const SIZE = 16;

/**
 * Cells with a list look like other cells, and the arrow shows on the selected
 * one, as in Excel. The editor's own pills cut the text short in Excel's
 * column widths.
 */
export function showListArrows(
  univer: Univer['univer'],
  isActive: (sheetId: string, row: number, column: number) => boolean,
  colors: () => { paper: string; pen: string }
): void {
  const registry = univer.__getInjector().get(DataValidatorRegistryService);
  for (const type of ['list', 'listMultiple']) {
    const validator = registry.getValidatorItem(type) as unknown as
      | {
          skipDefaultFontRender?: () => boolean;
          optionsInput?: string;
          canvasRender?: ListRender | null;
        }
      | undefined;
    const render = validator?.canvasRender;
    if (!validator || !render) continue;
    validator.skipDefaultFontRender = () => false;
    // Its only choice is between pills and arrows.
    validator.optionsInput = undefined;
    render.calcCellAutoHeight = undefined;
    render.calcCellAutoWidth = undefined;
    const box = ({ primaryWithCoord: cell }: CellInfo) => {
      const { startX, startY, endX, endY } = cell.isMergedMainCell
        ? cell.mergeInfo
        : cell;
      const size = Math.min(SIZE, endY - startY - 3, endX - startX - 3);
      return { x: endX - size - 2, y: endY - size - 2, size };
    };
    render.drawWith = (ctx, info) => {
      if (!isActive(info.subUnitId, info.row, info.col)) return;
      const { x, y, size } = box(info);
      const { paper, pen } = colors();
      const raw = (ctx as unknown as { _context: CanvasRenderingContext2D })
        ._context;
      raw.save();
      raw.fillStyle = pen;
      raw.fillRect(x, y, size, size);
      raw.strokeStyle = paper;
      raw.lineWidth = 1.5;
      raw.beginPath();
      raw.moveTo(x + size * 0.28, y + size * 0.41);
      raw.lineTo(x + size * 0.5, y + size * 0.63);
      raw.lineTo(x + size * 0.72, y + size * 0.41);
      raw.stroke();
      raw.restore();
    };
    render.isHit = (at, info) => {
      if (!isActive(info.subUnitId, info.row, info.col)) return false;
      const { x, y, size } = box(info);
      return (
        at.x >= x - 3 && at.x <= x + size + 3 && at.y >= y - 3 && at.y <= y + size + 3
      );
    };
  }
}
