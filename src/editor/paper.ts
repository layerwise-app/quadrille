import {
  SheetExtension,
  SHEET_EXTENSION_TYPE,
  type IDrawInfo,
  type SpreadsheetSkeleton,
  type UniverRenderingContext
} from '@univerjs/preset-sheets-core';
import type { IRange, IScale } from '@univerjs/presets';
import { config, type PaperColors } from '~/quadrille.config';

/** Colors the canvas uses now; switched with the theme. */
export const paper: { colors: PaperColors } = { colors: config.colors.light };

/** Draws the stronger line of quadrille paper under every 5th row. */
export class StrongLines extends SheetExtension {
  override uKey = 'QuadrilleStrongLines';
  override type = SHEET_EXTENSION_TYPE.GRID;
  // Above the plain grid lines and below cell fills and borders.
  protected override Z_INDEX = 20;

  override draw(
    ctx: UniverRenderingContext,
    _scale: IScale,
    skeleton: SpreadsheetSkeleton,
    _diff?: IRange[],
    more?: IDrawInfo
  ): void {
    const { rowHeightAccumulation, columnWidthAccumulation, showGridlines } =
      skeleton;
    if (showGridlines === 0) return;
    const every = config.strongLineEvery;
    ctx.save();
    ctx.setLineWidthByPrecision(1);
    ctx.strokeStyle = paper.colors.lineStrong;
    ctx.translateWithPrecisionRatio(0.5, 0.5);
    for (const range of more?.viewRanges ?? []) {
      const { startRow, endRow, startColumn, endColumn } = range;
      const left = columnWidthAccumulation[startColumn - 1] ?? 0;
      const right =
        columnWidthAccumulation[
          Math.min(endColumn, columnWidthAccumulation.length - 1)
        ] ?? 0;
      for (
        let row = Math.ceil((startRow + 1) / every) * every - 1;
        row <= endRow;
        row += every
      ) {
        const y = rowHeightAccumulation[row];
        if (y === undefined || !skeleton.getRowVisible(row)) continue;
        this.drawLine(ctx, skeleton, row, startColumn, endColumn, left, right, y);
      }
    }
    ctx.restore();
  }

  /** Leaves gaps where a merged cell or running text covers the line. */
  private drawLine(
    ctx: UniverRenderingContext,
    skeleton: SpreadsheetSkeleton,
    row: number,
    startColumn: number,
    endColumn: number,
    left: number,
    right: number,
    y: number
  ): void {
    const gaps = skeleton
      .getCurrentRowColumnSegmentMergeData({
        startRow: row,
        endRow: row + 1,
        startColumn,
        endColumn
      })
      .filter((m) => m.startRow <= row && m.endRow > row)
      .map((m) => [
        skeleton.columnWidthAccumulation[m.startColumn - 1] ?? 0,
        skeleton.columnWidthAccumulation[m.endColumn] ?? right
      ])
      .sort((a, b) => a[0]! - b[0]!);
    let x = left;
    ctx.beginPath();
    for (const [from, to] of gaps) {
      if (from! > x) {
        ctx.moveToByPrecision(x, y);
        ctx.lineToByPrecision(from!, y);
      }
      x = Math.max(x, to!);
    }
    if (x < right) {
      ctx.moveToByPrecision(x, y);
      ctx.lineToByPrecision(right, y);
    }
    ctx.stroke();
  }
}

/** The red margin line between the row numbers and the cells. */
export class MarginLine extends SheetExtension {
  override uKey = 'QuadrilleMargin';
  override type = SHEET_EXTENSION_TYPE.GRID;
  protected override Z_INDEX = 90;

  override draw(
    ctx: UniverRenderingContext,
    _scale: IScale,
    skeleton: SpreadsheetSkeleton
  ): void {
    const { rowHeaderWidth, rowTotalHeight } = skeleton;
    ctx.save();
    ctx.fillStyle = paper.colors.margin;
    ctx.fillRect(rowHeaderWidth - 1.5, 0, 1.5, rowTotalHeight + 2000);
    ctx.restore();
  }
}
