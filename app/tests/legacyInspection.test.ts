import { describe, expect, it } from 'vitest';
import { FLIGHT_FIELDS } from '../src/shared/flightFields';
import { inspectStoredRows } from '../src/shared/legacyInspection';
import type { FlightRow } from '../src/shared/types';

function row(overrides: Partial<FlightRow> = {}): FlightRow {
  return {
    rowNumber: 2,
    mawb: '15769002242',
    destination: 'STN',
    flightNo: 'QR8415',
    flightDate: '2026-10-19',
    pieces: 141,
    grossWeight: 2677,
    cbm: 17.1,
    chargeableWeight: null,
    shipper: 'RICH-SALE INTERNATIONAL',
    consignee: 'DFS WORLDWIDE',
    handlingInfo: 'TOTAL: (141) PACKAGES ONLY.',
    specialInstructions: '',
    notify: 'SAME AS CNEE',
    marks: '/',
    commodity: 'SPEAKER',
    ...overrides,
  };
}

describe('inspectStoredRows (legacy LOT preview)', () => {
  it('uses the standard field names as columns A-O', () => {
    const inspection = inspectStoredRows([row()]);
    expect(inspection.columns).toHaveLength(FLIGHT_FIELDS.length);
    expect(inspection.columns[0]).toEqual({ index: 0, letter: 'A', text: '總提運單號' });
    expect(inspection.columns[1]?.letter).toBe('B');
    expect(inspection.columns.at(-1)?.letter).toBe('O');
    expect(inspection.sheetName).toBe('已儲存的資料');
    expect(inspection.rebuilt).toBe(true);
  });

  it('assigns every field so no tag is left unassigned', () => {
    const inspection = inspectStoredRows([row()]);
    for (const [index, field] of FLIGHT_FIELDS.entries()) {
      expect(inspection.mapping[field]).toBe(index);
    }
  });

  it('prints the stored values, using an empty cell for a null weight', () => {
    const inspection = inspectStoredRows([row()]);
    const cells = inspection.preview[0]?.cells ?? [];
    expect(inspection.preview[0]?.rowNumber).toBe(2);
    expect(cells.slice(0, 7)).toEqual([
      '15769002242',
      'STN',
      'QR8415',
      '2026-10-19',
      '141',
      '2677',
      '17.1',
    ]);
    expect(cells[7]).toBe('');
    expect(cells[8]).toBe('RICH-SALE INTERNATIONAL');
  });

  it('previews at most twelve rows', () => {
    const rows = Array.from({ length: 20 }, (_, index) => row({ rowNumber: index + 2 }));
    const inspection = inspectStoredRows(rows);
    expect(inspection.preview).toHaveLength(12);
    expect(inspection.preview.at(-1)?.rowNumber).toBe(13);
  });

  it('still returns a usable (empty) preview for a LOT without rows', () => {
    const inspection = inspectStoredRows([]);
    expect(inspection.preview).toEqual([]);
    expect(inspection.columns).toHaveLength(FLIGHT_FIELDS.length);
  });
});
