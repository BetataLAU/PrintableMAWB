import { describe, expect, it } from 'vitest';
import { FLIGHT_FIELDS } from '../src/shared/flightFields';
import { parseFlightPlan } from '../src/shared/flightPlan';
import { REBUILT_SHEET_NAME, workbookFromRows } from '../src/shared/legacyWorkbook';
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
    shipper: 'RICH-SALE INTERNATIONAL\n20/F, BLOCK A',
    consignee: 'DFS WORLDWIDE',
    handlingInfo: 'TOTAL: (141) PACKAGES ONLY.\nBUP DO NOT BREAKDOWN.',
    specialInstructions: '',
    notify: 'SAME AS CNEE',
    marks: '/',
    commodity: 'SPEAKER',
    ...overrides,
  };
}

const everyField: Record<string, number> = {};
FLIGHT_FIELDS.forEach((field, index) => {
  everyField[field] = index;
});

describe('workbookFromRows (legacy LOT rebuild)', () => {
  it('writes the standard headers on the first row of the rebuilt sheet', () => {
    const inspection = parseFlightPlan(workbookFromRows([row()]), { dataStartRow: 2 });
    expect(inspection.sheetName).toBe(REBUILT_SHEET_NAME);
    expect(inspection.headerRow).toBe(1);
    expect(inspection.rows).toHaveLength(1);
    expect(inspection.rows[0]?.mawb).toBe('15769002242');
  });

  it('round-trips every stored field without changing the values', () => {
    const rows = [
      row(),
      row({ mawb: '15769001413', pieces: 0, grossWeight: 0, cbm: 0, chargeableWeight: 100 }),
      row({ mawb: '15769001531', shipper: '', commodity: '' }),
    ];
    const parsed = parseFlightPlan(workbookFromRows(rows), { mapping: everyField });
    expect(parsed.rows).toHaveLength(rows.length);
    rows.forEach((original, index) => {
      const next = parsed.rows[index];
      for (const field of FLIGHT_FIELDS) {
        expect(String(next?.[field] ?? ''), `${original.mawb}.${field}`).toBe(
          String(original[field] ?? ''),
        );
      }
    });
  });
});
