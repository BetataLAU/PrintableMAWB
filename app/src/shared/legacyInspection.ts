import { FLIGHT_FIELD_LABELS, FLIGHT_FIELDS, type FlightField } from './flightFields';
import type { FlightColumnPreview, FlightInspection, FlightPreviewRow } from './flightPlan';
import { REBUILT_SHEET_NAME } from './legacyWorkbook';
import type { FlightRow } from './types';

/** Rows shown in the preview before scrolling. */
const PREVIEW_ROWS = 12;

/** 0 -> A, 25 -> Z, 26 -> AA. */
function columnLetter(index: number): string {
  let rest = index + 1;
  let letter = '';
  while (rest > 0) {
    const remainder = (rest - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    rest = Math.floor((rest - 1) / 26);
  }
  return letter;
}

function cellText(value: unknown): string {
  return value === null || value === undefined ? '' : String(value);
}

/**
 * Preview for a LOT created before the workbook was kept on disk: the already
 * parsed rows are shown as the standard A-O sheet, so the mapping dialog stays
 * fully usable (applying it reproduces exactly the same rows).
 */
export function inspectStoredRows(rows: FlightRow[]): FlightInspection {
  const columns: FlightColumnPreview[] = FLIGHT_FIELDS.map((field, index) => ({
    index,
    letter: columnLetter(index),
    text: FLIGHT_FIELD_LABELS[field],
  }));
  const mapping: Partial<Record<FlightField, number>> = {};
  FLIGHT_FIELDS.forEach((field, index) => {
    mapping[field] = index;
  });
  const preview: FlightPreviewRow[] = rows.slice(0, PREVIEW_ROWS).map((row, offset) => ({
    rowNumber: offset + 2,
    cells: FLIGHT_FIELDS.map((field) => cellText(row[field])),
  }));

  return {
    sheetName: REBUILT_SHEET_NAME,
    headerRow: 1,
    dataStartRow: 2,
    columns,
    preview,
    mapping,
    rebuilt: true,
  };
}
