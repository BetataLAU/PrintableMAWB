/**
 * Rebuilds a workbook from the rows already stored in a LOT.
 *
 * Used for LOTs created before the uploaded workbook was kept: the parsed rows
 * are written back as a standard sheet (columns A-O = FLIGHT_FIELDS) so the
 * field mapping dialog stays fully usable instead of being read-only.
 */

import * as XLSX from 'xlsx';
import { FLIGHT_FIELD_LABELS, FLIGHT_FIELDS } from './flightFields';
import type { FlightRow } from './types';

export const REBUILT_SHEET_NAME = '已儲存的資料';

/** Header row + one row per stored MAWB, in FLIGHT_FIELDS order. */
export function workbookFromRows(rows: FlightRow[]): Uint8Array {
  const header = FLIGHT_FIELDS.map((field) => FLIGHT_FIELD_LABELS[field]);
  const body = rows.map((row) =>
    FLIGHT_FIELDS.map((field) => {
      const value = row[field];
      return value === null || value === undefined ? '' : value;
    }),
  );
  const sheet = XLSX.utils.aoa_to_sheet([header, ...body], { cellDates: false });
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, REBUILT_SHEET_NAME);
  return new Uint8Array(
    XLSX.write(book, { type: 'buffer', bookType: 'xlsx' }) as Buffer,
  );
}
