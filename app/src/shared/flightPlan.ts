import * as XLSX from 'xlsx';
import { toIsoDate } from './dates';
import {
  FLIGHT_FIELD_ALIASES,
  FLIGHT_FIELDS,
  type FlightField,
} from './flightFields';
import { normalizeHeader } from './headers';
import { parseMawb } from './mawbNumber';
import { cleanBlockText, cleanPartyText } from './text';
import type { FlightRow } from './types';

export type ColumnMap = Record<FlightField, number | null>;

export interface FlightHeader {
  /** Zero-based column index in the sheet. */
  index: number;
  /** Header text exactly as it appears in the workbook. */
  text: string;
}

export interface FlightPlanOptions {
  /** field -> zero-based column index chosen by the user. */
  mapping?: Partial<Record<FlightField, number>>;
  /** First data row (1-based) chosen in the UI; header is the row above. */
  dataStartRow?: number;
}

export interface FlightColumnPreview {
  /** Zero-based column index in the sheet. */
  index: number;
  /** Excel column letter, e.g. "A", "B", "AA". */
  letter: string;
  text: string;
}

export interface FlightPreviewRow {
  /** 1-based Excel row number. */
  rowNumber: number;
  /** One entry per FlightColumnPreview, in the same order. */
  cells: string[];
}

export interface FlightInspection {
  sheetName: string;
  /** 1-based header row. */
  headerRow: number;
  /** 1-based first data row (headerRow + 1). */
  dataStartRow: number;
  columns: FlightColumnPreview[];
  preview: FlightPreviewRow[];
  mapping: Partial<Record<FlightField, number>>;
  /**
   * True when the preview comes from a workbook rebuilt out of the stored rows
   * (legacy LOTs): the field mapping still works, but the columns are A-O.
   */
  rebuilt?: boolean;
}

export interface FlightPlanResult {
  sheetName: string;
  headerRow: number;
  headers: FlightHeader[];
  columns: ColumnMap;
  rows: FlightRow[];
  warnings: string[];
}

/** Raised when the MAWB column cannot be found; carries data for the mapping UI. */
export class FlightPlanColumnError extends Error {
  constructor(
    message: string,
    readonly headers: FlightHeader[],
    readonly columns: ColumnMap,
  ) {
    super(message);
    this.name = 'FlightPlanColumnError';
  }
}

const ALIASES = FLIGHT_FIELD_ALIASES;

export { normalizeHeader } from './headers';

function cellValue(sheet: XLSX.WorkSheet, row: number, column: number): unknown {
  return sheet[XLSX.utils.encode_cell({ r: row, c: column })]?.v;
}

/** Formatted cell text for the preview (dates use Excel's display text). */
function displayCell(sheet: XLSX.WorkSheet, row: number, column: number): string {
  const cell = sheet[XLSX.utils.encode_cell({ r: row, c: column })];
  if (!cell) return '';
  if (typeof cell.w === 'string') return cell.w;
  if (cell.v instanceof Date) return cell.v.toISOString().slice(0, 10);
  return String(cell.v ?? '');
}

function openSheet(buffer: Uint8Array): {
  sheetName: string;
  sheet: XLSX.WorkSheet;
  range: XLSX.Range;
} {
  const workbook = XLSX.read(buffer, { type: 'buffer' });
  const sheetName = workbook.SheetNames[0];
  if (!sheetName) throw new Error('航班計劃表沒有任何工作表');
  const sheet = workbook.Sheets[sheetName];
  if (!sheet?.['!ref']) throw new Error('航班計劃表是空的');
  return { sheetName, sheet, range: XLSX.utils.decode_range(sheet['!ref']) };
}

/** Uses the manual data-start row when provided, otherwise auto detection. */
function resolveHeaderRow(
  sheet: XLSX.WorkSheet,
  range: XLSX.Range,
  options: FlightPlanOptions,
): number {
  if (typeof options.dataStartRow === 'number' && Number.isFinite(options.dataStartRow)) {
    const requested = Math.round(options.dataStartRow) - 2;
    return Math.min(Math.max(requested, range.s.r), range.e.r);
  }
  return detectHeaderRow(sheet, range);
}

function detectHeaderRow(sheet: XLSX.WorkSheet, range: XLSX.Range): number {
  let best = { row: range.s.r, score: 0 };
  const lastRow = Math.min(range.s.r + 20, range.e.r);
  for (let row = range.s.r; row <= lastRow; row += 1) {
    let score = 0;
    for (let column = range.s.c; column <= range.e.c; column += 1) {
      const header = normalizeHeader(cellValue(sheet, row, column));
      if (!header) continue;
      if (Object.values(ALIASES).some((aliases) => aliases.includes(header))) score += 1;
    }
    if (score > best.score) best = { row, score };
  }
  return best.row;
}


function readHeaders(
  sheet: XLSX.WorkSheet,
  range: XLSX.Range,
  headerRow: number,
): FlightHeader[] {
  const headers: FlightHeader[] = [];
  for (let column = range.s.c; column <= range.e.c; column += 1) {
    const text = String(cellValue(sheet, headerRow, column) ?? '').trim();
    if (text) headers.push({ index: column, text });
  }
  return headers;
}

function applyMapping(
  columns: ColumnMap,
  mapping: Partial<Record<FlightField, number>> | undefined,
  range: XLSX.Range,
): void {
  if (!mapping) return;
  for (const field of FLIGHT_FIELDS) {
    const column = mapping[field];
    if (typeof column === 'number' && column >= range.s.c && column <= range.e.c) {
      columns[field] = column;
    }
  }
}

function detectColumns(sheet: XLSX.WorkSheet, range: XLSX.Range, headerRow: number): ColumnMap {
  const columns = Object.fromEntries(
    FLIGHT_FIELDS.map((field) => [field, null]),
  ) as ColumnMap;

  for (let column = range.s.c; column <= range.e.c; column += 1) {
    const header = normalizeHeader(cellValue(sheet, headerRow, column));
    if (!header) continue;
    for (const field of FLIGHT_FIELDS) {
      if (columns[field] !== null) continue;
      if (ALIASES[field].includes(header)) columns[field] = column;
    }
  }
  return columns;
}

function toNumber(value: unknown): number {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  const parsed = Number(String(value ?? '').replace(/[^0-9.\-]/gu, ''));
  return Number.isFinite(parsed) ? parsed : 0;
}

export function parseFlightPlan(
  buffer: Uint8Array,
  options: FlightPlanOptions = {},
): FlightPlanResult {
  const { sheetName, sheet, range } = openSheet(buffer);
  const headerRow = resolveHeaderRow(sheet, range, options);
  const headers = readHeaders(sheet, range, headerRow);
  const columns = detectColumns(sheet, range, headerRow);
  applyMapping(columns, options.mapping, range);
  const warnings: string[] = [];

  if (columns.mawb === null) {
    throw new FlightPlanColumnError(
      '找不到「總提運單號」欄位，請確認欄位標題或在匯入視窗手動指定。',
      headers,
      columns,
    );
  }

  const rows: FlightRow[] = [];
  const seen = new Set<string>();
  const get = (row: number, field: FlightField): unknown => {
    const column = columns[field];
    return column === null ? undefined : cellValue(sheet, row, column);
  };

  for (let row = headerRow + 1; row <= range.e.r; row += 1) {
    const parsed = parseMawb(get(row, 'mawb') as string | number);
    if (!parsed) continue;

    const dateIso = toIsoDate(get(row, 'flightDate'));
    if (!dateIso) {
      warnings.push(`第 ${row + 1} 列的航班日期無法辨識，已略過 (${parsed.digits})`);
      continue;
    }
    if (seen.has(parsed.digits)) {
      warnings.push(`MAWB ${parsed.digits} 重複出現（第 ${row + 1} 列），已略過。`);
      continue;
    }
    seen.add(parsed.digits);

    const chargeableRaw = get(row, 'chargeableWeight');
    const chargeableWeight =
      chargeableRaw === undefined || chargeableRaw === '' ? null : toNumber(chargeableRaw);

    rows.push({
      rowNumber: row + 1,
      mawb: parsed.digits,
      destination: String(get(row, 'destination') ?? '').trim().toUpperCase(),
      flightNo: String(get(row, 'flightNo') ?? '').trim().toUpperCase(),
      flightDate: dateIso,
      pieces: toNumber(get(row, 'pieces')),
      grossWeight: toNumber(get(row, 'grossWeight')),
      cbm: toNumber(get(row, 'cbm')),
      chargeableWeight,
      shipper: cleanPartyText(String(get(row, 'shipper') ?? '')),
      consignee: cleanPartyText(String(get(row, 'consignee') ?? '')),
      handlingInfo: cleanBlockText(String(get(row, 'handlingInfo') ?? '')),
      specialInstructions: cleanBlockText(String(get(row, 'specialInstructions') ?? '')),
      notify: String(get(row, 'notify') ?? '').trim(),
      marks: String(get(row, 'marks') ?? '').trim(),
      commodity: cleanBlockText(String(get(row, 'commodity') ?? '')),
    });
  }

  if (rows.length === 0) warnings.push('航班計劃表內找不到任何有效的 MAWB 資料列。');
  const missing = (Object.keys(columns) as FlightField[]).filter((field) => columns[field] === null);
  if (missing.length > 0) warnings.push(`以下欄位未對應到：${missing.join(', ')}`);

  return { sheetName, headerRow: headerRow + 1, headers, columns, rows, warnings };
}

/**
 * Read-only view of the sheet used by the field mapping dialog: column letters,
 * header text and the first rows of data. Never writes anything.
 */
export function inspectFlightPlan(
  buffer: Uint8Array,
  options: FlightPlanOptions = {},
): FlightInspection {
  const { sheetName, sheet, range } = openSheet(buffer);
  const headerRow = resolveHeaderRow(sheet, range, options);

  const columns: FlightColumnPreview[] = [];
  for (let column = range.s.c; column <= range.e.c; column += 1) {
    columns.push({
      index: column,
      letter: XLSX.utils.encode_col(column),
      text: String(cellValue(sheet, headerRow, column) ?? '').trim(),
    });
  }

  const detected = detectColumns(sheet, range, headerRow);
  applyMapping(detected, options.mapping, range);
  const mapping: Partial<Record<FlightField, number>> = {};
  for (const field of FLIGHT_FIELDS) {
    const index = detected[field];
    if (index !== null) mapping[field] = index;
  }

  const start = headerRow + 1;
  const preview: FlightPreviewRow[] = [];
  for (let row = start; row <= Math.min(range.e.r, start + 11); row += 1) {
    preview.push({
      rowNumber: row + 1,
      cells: columns.map((column) => displayCell(sheet, row, column.index)),
    });
  }

  return {
    sheetName,
    headerRow: headerRow + 1,
    dataStartRow: start + 1,
    columns,
    preview,
    mapping,
  };
}
