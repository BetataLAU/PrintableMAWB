import * as XLSX from 'xlsx';
import { describe, expect, it } from 'vitest';
import { parseListing } from '../src/shared/listing';

function listingWorkbook(sheetNames: string[]): Uint8Array {
  const book = XLSX.utils.book_new();
  for (const name of sheetNames) {
    const sheet = XLSX.utils.aoa_to_sheet([
      ['MAWB#', 'Dest', 'PCS', 'WT'],
      ['157-69001925', 'STN', 10, 100],
    ]);
    XLSX.utils.book_append_sheet(book, sheet, name);
  }
  return new Uint8Array(XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }) as Buffer);
}

describe('parseListing sheet selection', () => {
  it('uses the flight month sheet when it exists', () => {
    const result = parseListing(listingWorkbook(['202609', '202610']), {
      flightDate: '2026-10-19',
    });
    expect(result.sheetName).toBe('202610');
    expect(result.warnings).toEqual([]);
  });

  it('warns when the month sheet is missing and falls back', () => {
    const result = parseListing(listingWorkbook(['202609']), { flightDate: '2026-10-19' });
    expect(result.sheetName).toBe('202609');
    expect(result.warnings.join(' ')).toContain('找不到 202610');
    expect(result.blocks.get('15769001925')?.totalWeight).toBe(100);
  });
});
