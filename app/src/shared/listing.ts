import * as XLSX from 'xlsx';
import { normalizeMawb, parseMawb } from './mawbNumber';
import type { ListingBlock, ListingLine } from './types';

export interface ListingResult {
  sheetName: string;
  blocks: Map<string, ListingBlock>;
  warnings: string[];
}

interface ColumnMap {
  mawb: number;
  destination: number | null;
  pieces: number | null;
  weight: number | null;
  cbm: number | null;
  type: number | null;
  uld: number | null;
  contour: number | null;
  remark: number | null;
}

function normalize(value: unknown): string {
  return String(value ?? '')
    .replace(/[\s'’.:#()（）\-_/\\]/gu, '')
    .toLowerCase();
}

function cell(sheet: XLSX.WorkSheet, row: number, column: number | null): unknown {
  if (column === null) return undefined;
  return sheet[XLSX.utils.encode_cell({ r: row, c: column })]?.v;
}

function toNumber(value: unknown): number {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  const parsed = Number(String(value ?? '').replace(/[^0-9.\-]/gu, ''));
  return Number.isFinite(parsed) ? parsed : 0;
}

function toText(value: unknown): string {
  return String(value ?? '').trim();
}

function findHeaderRow(sheet: XLSX.WorkSheet, range: XLSX.Range): number | null {
  const lastRow = Math.min(range.s.r + 10, range.e.r);
  for (let row = range.s.r; row <= lastRow; row += 1) {
    for (let column = range.s.c; column <= range.e.c; column += 1) {
      const header = normalize(cell(sheet, row, column));
      if (header === 'mawb' || header === 'mawb#') return row;
    }
  }
  return null;
}

function mapColumns(sheet: XLSX.WorkSheet, range: XLSX.Range, headerRow: number): ColumnMap {
  const map: ColumnMap = {
    mawb: -1,
    destination: null,
    pieces: null,
    weight: null,
    cbm: null,
    type: null,
    uld: null,
    contour: null,
    remark: null,
  };
  for (let column = range.s.c; column <= range.e.c; column += 1) {
    const header = normalize(cell(sheet, headerRow, column));
    if (header === 'mawb' || header === 'mawb#') map.mawb = column;
    else if (header === 'dest' || header === 'destination') map.destination = column;
    else if (header === 'pcs' || header === 'pieces') map.pieces = column;
    else if (header === 'wt' || header === 'weight') map.weight = column;
    else if (header === 'cbm') map.cbm = column;
    else if (header === 'type') map.type = column;
    else if (header === 'uld' || header === 'uld#') map.uld = column;
    else if (header === 'contour') map.contour = column;
    else if (header === 'remark') map.remark = column;
  }
  return map;
}

function sumBlock(lines: ListingLine[]): ListingBlock {
  const totalPieces = lines.reduce(
    (total, line) => total + (line.type.toUpperCase() === 'P' ? 1 : line.pieces),
    0,
  );
  const totalWeight = Math.round(lines.reduce((total, line) => total + line.weight, 0) * 1000) / 1000;
  const first = lines[0];
  return {
    mawb: first?.mawb ?? '',
    lines,
    totalPieces,
    totalWeight,
    cbm: first?.cbm ?? 0,
    firstType: first?.type ?? '',
  };
}

function parseLine(
  sheet: XLSX.WorkSheet,
  row: number,
  columns: ColumnMap,
  mawb: string,
): ListingLine {
  return {
    mawb,
    destination: toText(cell(sheet, row, columns.destination)).toUpperCase(),
    pieces: toNumber(cell(sheet, row, columns.pieces)),
    weight: toNumber(cell(sheet, row, columns.weight)),
    cbm: toNumber(cell(sheet, row, columns.cbm)),
    type: toText(cell(sheet, row, columns.type)).toUpperCase(),
    uld: toText(cell(sheet, row, columns.uld)),
    contour: toText(cell(sheet, row, columns.contour)),
    remark: toText(cell(sheet, row, columns.remark)),
  };
}

function hasData(line: ListingLine): boolean {
  return line.pieces > 0 || line.weight > 0 || line.uld.length > 0;
}

/**
 * Reads only the month sheet when possible. The listing workbook has 30 sheets
 * and a full parse costs ~340ms; restricting `sheets` drops it to ~55ms.
 * Falls back to a full read when the month sheet is missing or empty.
 */
function readWorkbook(buffer: Uint8Array, month: string | undefined): XLSX.WorkBook {
  if (!month) return XLSX.read(buffer, { type: 'buffer' });
  const partial = XLSX.read(buffer, { type: 'buffer', sheets: month });
  return partial.Sheets[month]?.['!ref'] ? partial : XLSX.read(buffer, { type: 'buffer' });
}

export function parseListing(
  buffer: Uint8Array,
  options: { sheetName?: string; flightDate?: string } = {},
): ListingResult {
  const month = options.flightDate?.slice(0, 7).replace('-', '');
  const workbook = readWorkbook(buffer, month);
  const monthSheet = month
    ? workbook.SheetNames.find((name) => name === month)
    : undefined;
  const sheetName = options.sheetName ?? monthSheet ?? workbook.SheetNames[0];

  if (!sheetName) throw new Error('HC HIN LISTING 沒有任何工作表');
  const sheet = workbook.Sheets[sheetName];
  if (!sheet?.['!ref']) throw new Error(`工作表 ${sheetName} 是空的`);

  const range = XLSX.utils.decode_range(sheet['!ref']);
  const headerRow = findHeaderRow(sheet, range);
  if (headerRow === null) throw new Error('找不到 MAWB# 欄位，請確認 LISTING 格式。');
  const columns = mapColumns(sheet, range, headerRow);

  const blocks = new Map<string, ListingBlock>();
  const warnings: string[] = [];
  if (month && !options.sheetName && !monthSheet) {
    warnings.push(`LISTING 內找不到 ${month} 工作表，已改用 ${sheetName}。`);
  }
  let current: { mawb: string; lines: ListingLine[] } | null = null;

  const close = (): void => {
    if (!current || current.lines.length === 0) return;
    blocks.set(current.mawb, sumBlock(current.lines));
    current = null;
  };

  for (let row = headerRow + 1; row <= range.e.r; row += 1) {
    const raw = cell(sheet, row, columns.mawb);
    const text = toText(raw);
    const parsed = parseMawb(text);

    if (parsed) {
      close();
      current = { mawb: parsed.digits, lines: [parseLine(sheet, row, columns, parsed.digits)] };
      continue;
    }
    if (text === '.' && current) {
      const line = parseLine(sheet, row, columns, current.mawb);
      if (hasData(line)) current.lines.push(line);
      continue;
    }
    if (current && normalizeMawb(text) === '' && text === '') {
      const line = parseLine(sheet, row, columns, current.mawb);
      if (hasData(line)) current.lines.push(line);
      continue;
    }
  }
  close();

  if (blocks.size === 0) warnings.push('LISTING 內找不到任何 MAWB 記錄。');
  return { sheetName, blocks, warnings };
}
