import { describe, expect, it } from 'vitest';
import {
  clampColumnWidth,
  DEFAULT_COLUMN_WIDTH,
  MAX_COLUMN_WIDTH,
  MIN_COLUMN_WIDTH,
  previewTableWidth,
  widthFor,
} from '../src/shared/columnWidths';

describe('preview column widths', () => {
  it('starts every column at the same default width', () => {
    expect(widthFor({}, 'A')).toBe(DEFAULT_COLUMN_WIDTH);
    expect(widthFor({}, 'B')).toBe(DEFAULT_COLUMN_WIDTH);
    expect(widthFor({}, 'C')).toBe(DEFAULT_COLUMN_WIDTH);
  });

  it('keeps a width the user dragged', () => {
    expect(widthFor({ B: 200 }, 'B')).toBe(200);
    expect(widthFor({ B: 200 }, 'C')).toBe(DEFAULT_COLUMN_WIDTH);
  });

  it('clamps extremes and rounds sub-pixel drag positions', () => {
    expect(clampColumnWidth(10)).toBe(MIN_COLUMN_WIDTH);
    expect(clampColumnWidth(9999)).toBe(MAX_COLUMN_WIDTH);
    expect(clampColumnWidth(160.6)).toBe(161);
    expect(clampColumnWidth(Number.NaN)).toBe(DEFAULT_COLUMN_WIDTH);
  });

  it('sums the row number column and every preview column', () => {
    expect(previewTableWidth(['A', 'B', 'C'], {}, 44)).toBe(44 + DEFAULT_COLUMN_WIDTH * 3);
    expect(previewTableWidth(['A', 'B'], { B: 200 }, 44)).toBe(
      44 + DEFAULT_COLUMN_WIDTH + 200,
    );
    expect(previewTableWidth([], {}, 44)).toBe(44);
  });
});
