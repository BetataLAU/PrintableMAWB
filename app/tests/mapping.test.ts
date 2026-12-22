import * as XLSX from 'xlsx';
import { describe, expect, it } from 'vitest';
import {
  FlightPlanColumnError,
  inspectFlightPlan,
  parseFlightPlan,
  type ColumnMap,
} from '../src/shared/flightPlan';

const HEADERS = ['單號', '目的站', '航班日期', '件數', '毛重', '體積'];
const VALUES = ['157-69001925', 'STN', '2026-10-19', 10, 100, 1.2];

function workbook(): Uint8Array {
  const book = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([HEADERS, VALUES]);
  XLSX.utils.book_append_sheet(book, sheet, 'Sheet1');
  return new Uint8Array(XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }) as Buffer);
}

function workbookFrom(rows: (string | number)[][]): Uint8Array {
  const book = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(book, sheet, 'Sheet1');
  return new Uint8Array(XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }) as Buffer);
}

describe('manual column mapping', () => {
  it('reports headers and columns when the MAWB column is not recognised', () => {
    let caught: unknown;
    try {
      parseFlightPlan(workbook());
    } catch (error) {
      caught = error;
    }
    expect(caught).toBeInstanceOf(FlightPlanColumnError);
    const columnError = caught as FlightPlanColumnError;
    expect(columnError.headers.map((header) => header.text)).toContain('單號');
    expect(columnError.columns.mawb).toBeNull();
    expect((columnError.columns as ColumnMap).destination).toBe(1);
  });

  it('uses the column indexes chosen in the import screen', () => {
    const result = parseFlightPlan(workbook(), { mapping: { mawb: 0 } });
    expect(result.rows).toHaveLength(1);
    expect(result.rows[0]).toMatchObject({
      mawb: '15769001925',
      destination: 'STN',
      pieces: 10,
      grossWeight: 100,
      cbm: 1.2,
    });
    expect(result.columns.mawb).toBe(0);
    expect(result.headers[0]).toEqual({ index: 0, text: '單號' });
  });

  it('ignores mappings outside the used sheet range', () => {
    let caught: unknown;
    try {
      parseFlightPlan(workbook(), { mapping: { mawb: 999 } });
    } catch (error) {
      caught = error;
    }
    expect(caught).toBeInstanceOf(FlightPlanColumnError);
  });

  it('skips duplicate MAWB rows and reports them', () => {
    const book = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([
      ['總提運單號', '目的站', '航班日期', '件數', '毛重'],
      ['157-69001925', 'STN', '2026-10-19', 10, 100],
      ['157-69001925', 'STN', '2026-10-19', 10, 100],
    ]);
    XLSX.utils.book_append_sheet(book, sheet, 'Sheet1');
    const buffer = new Uint8Array(
      XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
    );
    const result = parseFlightPlan(buffer);
    expect(result.rows).toHaveLength(1);
    expect(result.warnings.join(' ')).toContain('重複出現');
  });
});

describe('inspectFlightPlan', () => {
  it('returns column letters, preview rows and auto mapping', () => {
    const inspection = inspectFlightPlan(workbook());
    expect(inspection.columns.map((column) => column.letter)).toEqual([
      'A',
      'B',
      'C',
      'D',
      'E',
      'F',
    ]);
    expect(inspection.columns[0]?.text).toBe('單號');
    expect(inspection.mapping.mawb).toBeUndefined();
    expect(inspection.mapping.destination).toBe(1);
    expect(inspection.preview[0]?.cells[0]).toBe('157-69001925');
    expect(inspection.dataStartRow).toBe(2);
  });

  it('uses dataStartRow to choose the header row', () => {
    const buffer = workbookFrom([
      ['航班計劃表'],
      ['總提運單號', '目的站', '航班日期', '件數', '毛重'],
      ['157-69001925', 'STN', '2026-10-19', 10, 100],
    ]);
    const inspection = inspectFlightPlan(buffer, { dataStartRow: 3 });
    expect(inspection.headerRow).toBe(2);
    expect(inspection.dataStartRow).toBe(3);
    expect(inspection.preview[0]?.rowNumber).toBe(3);
    expect(inspection.preview[0]?.cells[0]).toBe('157-69001925');
    expect(inspection.mapping.mawb).toBe(0);
  });
});
