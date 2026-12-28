import type { Anchor, Sheet } from './types';

/** Pixel sizes, using the 7 px digits of Excel's default font. */
export const EMU = 9525;
const DIGIT = 7;

export const widthToPixels = (width: number) =>
  Math.trunc(((256 * width + Math.trunc(128 / DIGIT)) / 256) * DIGIT);

/** 9.140625 for 64 px, the way Excel stores it. */
export const pixelsToWidth = (pixels: number) =>
  Math.trunc((pixels / DIGIT) * 256) / 256;

export const pointsToPixels = (points: number) =>
  Math.round((points / 0.75) * 100) / 100;
export const pixelsToPoints = (pixels: number) =>
  Math.round(pixels * 0.75 * 100) / 100;

export function columnWidth(sheet: Sheet, column: number): number {
  const info = sheet.columnData?.[column];
  return info?.hd ? 0 : (info?.w ?? sheet.defaultColumnWidth ?? 64);
}

export function rowHeight(sheet: Sheet, row: number): number {
  const info = sheet.rowData?.[row];
  if (info?.hd) return 0;
  const auto = info?.ia === undefined || info.ia === 1 ? info?.ah : undefined;
  return auto ?? info?.h ?? sheet.defaultRowHeight ?? 20;
}

export function anchorPoint(sheet: Sheet, anchor: Anchor) {
  let left = 0;
  let top = 0;
  for (let c = 0; c < anchor.column; c++) left += columnWidth(sheet, c);
  for (let r = 0; r < anchor.row; r++) top += rowHeight(sheet, r);
  return {
    left: left + Math.min(anchor.columnOffset, columnWidth(sheet, anchor.column)),
    top: top + Math.min(anchor.rowOffset, rowHeight(sheet, anchor.row))
  };
}

export function anchorAt(sheet: Sheet, left: number, top: number): Anchor {
  let column = 0;
  let row = 0;
  let x = Math.max(0, left);
  let y = Math.max(0, top);
  while (column < 16383 && x > columnWidth(sheet, column))
    x -= columnWidth(sheet, column++);
  while (row < 1_048_575 && y > rowHeight(sheet, row))
    y -= rowHeight(sheet, row++);
  return { column, columnOffset: x, row, rowOffset: y };
}

export function anchorBox(sheet: Sheet, from: Anchor, to: Anchor) {
  const a = anchorPoint(sheet, from);
  const b = anchorPoint(sheet, to);
  return {
    left: a.left,
    top: a.top,
    width: Math.max(1, b.left - a.left),
    height: Math.max(1, b.top - a.top)
  };
}
