/**
 * Header matching shared by the importer (server) and the mapping dialog (web).
 * Kept free of xlsx imports so the browser bundle stays small.
 */

import { FLIGHT_FIELD_ALIASES, type FlightField } from './flightFields';

/** Lower-cased header with spaces and punctuation removed (same as the importer). */
export function normalizeHeader(value: unknown): string {
  return String(value ?? '')
    .replace(/[\s'’"“”.,:;()（）[\]\-_/\\]/gu, '')
    .toLowerCase();
}

export interface HeaderColumn {
  /** Zero-based column index in the sheet. */
  index: number;
  /** Header text exactly as it appears in the sheet. */
  text: string;
}

/**
 * Finds the column whose header matches one of the field's aliases.
 * When the same header appears twice, a column not used by another field wins;
 * otherwise the first match is returned. `null` means "please drag it manually".
 */
export function findColumnForField(
  field: FlightField,
  columns: HeaderColumn[],
  mapping: Partial<Record<FlightField, number>> = {},
): number | null {
  const aliases = FLIGHT_FIELD_ALIASES[field];
  const used = new Set(Object.values(mapping));
  const matches = columns.filter((column) => {
    const header = normalizeHeader(column.text);
    return header !== '' && aliases.includes(header);
  });
  const free = matches.find((column) => !used.has(column.index));
  return (free ?? matches[0])?.index ?? null;
}
