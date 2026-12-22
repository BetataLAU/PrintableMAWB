/**
 * Column widths for the "預覽與定義欄位" preview table.
 *
 * Every column starts at the same width so long cells (e.g. shipper/consignee in
 * A/B) can no longer stretch their column, and the user can drag a header edge
 * to resize it.
 */

export const DEFAULT_COLUMN_WIDTH = 130;
export const MIN_COLUMN_WIDTH = 60;
export const MAX_COLUMN_WIDTH = 480;

/** Keeps a dragged width inside the usable range; NaN falls back to the default. */
export function clampColumnWidth(width: number): number {
  if (!Number.isFinite(width)) return DEFAULT_COLUMN_WIDTH;
  return Math.min(Math.max(Math.round(width), MIN_COLUMN_WIDTH), MAX_COLUMN_WIDTH);
}

/** Width of one column letter; unknown letters use the default (A/B = C/D/E). */
export function widthFor(widths: Record<string, number>, letter: string): number {
  return clampColumnWidth(widths[letter] ?? DEFAULT_COLUMN_WIDTH);
}

/** Exact table width so the fixed layout never stretches a column. */
export function previewTableWidth(
  columnLetters: string[],
  widths: Record<string, number>,
  rowNumberWidth: number,
): number {
  return columnLetters.reduce((total, letter) => total + widthFor(widths, letter), rowNumberWidth);
}
