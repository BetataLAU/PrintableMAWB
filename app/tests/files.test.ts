import { describe, expect, it } from 'vitest';
import { isExcelFileName } from '../src/shared/files';

describe('isExcelFileName', () => {
  it('accepts xlsx and xls in any case', () => {
    expect(isExcelFileName('flight.xlsx')).toBe(true);
    expect(isExcelFileName('LISTING.XLS')).toBe(true);
  });

  it('rejects other file types and empty names', () => {
    expect(isExcelFileName('notes.pdf')).toBe(false);
    expect(isExcelFileName('archive.xlsx.zip')).toBe(false);
    expect(isExcelFileName('')).toBe(false);
  });
});
