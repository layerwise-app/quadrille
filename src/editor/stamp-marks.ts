import {
  SheetExtension,
  SHEET_EXTENSION_TYPE,
  type SpreadsheetSkeleton,
  type UniverRenderingContext
} from '@univerjs/preset-sheets-core';
import type { IScale } from '@univerjs/presets';
import { shortDate } from '~/lib/format';
import type { Stamp, StampState } from '~/workbook/stamps';

const INK = {
  light: { valid: '#2b3c9b', outdated: '#a63a2c', waiting: '#6d759a' },
  dark: { valid: '#a9b6ff', outdated: '#f0937f', waiting: '#8a93bb' }
};

/** Draws each stamp around its range, with its name and date below. */
export class StampMarks extends SheetExtension {
  override uKey = 'QuadrilleStamps';
  override type = SHEET_EXTENSION_TYPE.GRID;
  protected override Z_INDEX = 80;

  constructor(
    private read: () => {
      stamps: Stamp[];
      state: (id: string) => StampState;
      dark: boolean;
    }
  ) {
    super();
  }

  override draw(
    ctx: UniverRenderingContext,
    _scale: IScale,
    skeleton: SpreadsheetSkeleton
  ): void {
    const { stamps, state, dark } = this.read();
    const sheetId = skeleton.worksheet.getSheetId();
    const { rowHeightAccumulation: ys, columnWidthAccumulation: xs } = skeleton;
    for (const stamp of stamps) {
      if (stamp.sheetId !== sheetId) continue;
      const { range } = stamp;
      const is = state(stamp.id);
      const color = INK[dark ? 'dark' : 'light'][is];
      const x = xs[range.startColumn - 1] ?? 0;
      const y = ys[range.startRow - 1] ?? 0;
      const right = xs[Math.min(range.endColumn, xs.length - 1)] ?? x;
      const bottom = ys[Math.min(range.endRow, ys.length - 1)] ?? y;
      ctx.save();
      // These colors are already right for the theme, so the context that
      // recolors for dark mode is skipped.
      const raw = (ctx as unknown as { _context: CanvasRenderingContext2D })
        ._context;
      raw.strokeStyle = color;
      raw.fillStyle = color;
      if (is === 'waiting') raw.setLineDash([2, 3]);
      else if (is === 'outdated') raw.setLineDash([6, 3]);
      raw.lineWidth = 1.5;
      raw.strokeRect(x + 0.75, y + 0.75, right - x - 1.5, bottom - y - 1.5);
      if (is === 'valid') {
        raw.lineWidth = 0.75;
        raw.strokeRect(x + 3, y + 3, right - x - 6, bottom - y - 6);
      }
      raw.setLineDash([]);
      const text =
        is === 'waiting'
          ? `Needs approval${stamp.approverName ? ` by ${stamp.approverName}` : ''}`
          : `${is === 'valid' ? 'Approved' : 'Out of date'}  ${stamp.stampedBy}, ${shortDate(stamp.stampedAt!)}`;
      raw.font = "600 11px 'Archivo Variable', Arial";
      raw.textAlign = 'left';
      raw.textBaseline = 'middle';
      const width = raw.measureText(text).width + 14;
      const left = Math.max(x, right - width);
      raw.fillRect(left, bottom, width, 18);
      raw.fillStyle = dark ? '#13172a' : '#fbfcff';
      raw.fillText(text, left + 7, bottom + 9.5);
      ctx.restore();
    }
  }
}
