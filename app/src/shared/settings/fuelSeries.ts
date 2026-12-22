/**
 * Data for the airline fuel-surcharge history chart.
 *
 * The settings page filters the table as the user types and draws one line chart
 * per matching airline. Everything except the SVG itself lives here so it can be
 * unit tested: filtering, grouping, ordering and the Y-axis bounds.
 */

import { round2 } from '../format';
import type { AirlineSettings, FuelRateRow } from './types';

/** One airline's history, oldest first (one entry per effective date). */
export interface FuelSeries {
  dates: string[];
  shortHaul: number[];
  mediumHaul: number[];
  longHaul: number[];
  /** Rounded top of the Y axis; never 0 so an all-zero row still draws. */
  maxRate: number;
  /** Gridlines from bottom to top (0 / half / max). */
  ticks: number[];
}

/** One chart: the airline label plus its rows, oldest first. */
export interface FuelChartGroup {
  airline: string;
  label: string;
  rows: FuelRateRow[];
}

/** Axis steps that keep the labels short (HKD/kg is a small number). */
const NICE_STEPS = [1, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10];

/** "157 (QR) QATAR AIRWAYS"; unknown prefixes keep the bare code. */
export function airlineLabel(airline: string, airlines: Record<string, AirlineSettings>): string {
  if (!airline) return '（未指定航空公司）';
  const master = airlines[airline];
  if (!master) return airline;
  const code = master.code ? ` (${master.code})` : '';
  return `${airline}${code} ${master.name}`.trim();
}

/**
 * Every whitespace-separated token must match the prefix, 2-letter code, name or
 * effective date (case-insensitive). An empty query keeps every row.
 */
export function matchesFuelQuery(
  row: FuelRateRow,
  airlines: Record<string, AirlineSettings>,
  query: string,
): boolean {
  const tokens = query.trim().toLowerCase().split(/\s+/u).filter(Boolean);
  if (tokens.length === 0) return true;
  const master = airlines[row.airline];
  const haystack = [row.airline, master?.code ?? '', master?.name ?? '', row.effectiveFrom]
    .join(' ')
    .toLowerCase();
  return tokens.every((token) => haystack.includes(token));
}

/** Oldest first; the sort is stable for rows sharing an effective date. */
export function sortFuelRows(rows: FuelRateRow[]): FuelRateRow[] {
  return rows.slice().sort((a, b) => a.effectiveFrom.localeCompare(b.effectiveFrom));
}

/** Fixed table order: airline ascending, newest effective date first. */
export function orderFuelRows(rows: FuelRateRow[]): FuelRateRow[] {
  return rows
    .slice()
    .sort(
      (a, b) =>
        a.airline.localeCompare(b.airline) || b.effectiveFrom.localeCompare(a.effectiveFrom),
    );
}

/**
 * Keeps the frozen table order. Rows added after the snapshot was taken are
 * appended (in storage order) instead of jumping into their sorted slot, so a
 * half-typed new row never moves while the user is editing it.
 */
export function applyFuelOrder(order: string[], rows: FuelRateRow[]): FuelRateRow[] {
  const byId = new Map(rows.map((row) => [row.id, row]));
  const listed = new Set(order);
  const ordered = order
    .map((id) => byId.get(id))
    .filter((row): row is FuelRateRow => row !== undefined);
  return [...ordered, ...rows.filter((row) => !listed.has(row.id))];
}

/** Rows matching the query, in the fixed table order. */
export function filterFuelRows(
  rows: FuelRateRow[],
  airlines: Record<string, AirlineSettings>,
  query: string,
): FuelRateRow[] {
  return orderFuelRows(rows.filter((row) => matchesFuelQuery(row, airlines, query)));
}

/** Groups the rows matching `query` by airline (oldest first) for the charts. */
export function fuelChartGroups(
  rows: FuelRateRow[],
  airlines: Record<string, AirlineSettings>,
  query: string,
): FuelChartGroup[] {
  const byAirline = new Map<string, FuelRateRow[]>();
  for (const row of filterFuelRows(rows, airlines, query)) {
    const list = byAirline.get(row.airline);
    if (list) list.push(row);
    else byAirline.set(row.airline, [row]);
  }
  return [...byAirline.entries()]
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([airline, list]) => ({
      airline,
      label: airlineLabel(airline, airlines),
      rows: sortFuelRows(list),
    }));
}

/** Rounds a maximum up to 1 / 1.5 / 2 / 2.5 / 3 / 4 / 5 / 6 / 8 / 10 × 10^n. */
export function niceRateMax(value: number): number {
  if (!Number.isFinite(value) || value <= 0) return 1;
  const magnitude = 10 ** Math.floor(Math.log10(value));
  for (const step of NICE_STEPS) {
    const candidate = round2(step * magnitude);
    if (value <= candidate + 1e-9) return candidate;
  }
  return round2(10 * magnitude);
}

/** Chart-ready arrays for one airline (call with rows of a single airline). */
export function fuelSeries(rows: FuelRateRow[]): FuelSeries {
  const sorted = sortFuelRows(rows);
  const values = sorted.flatMap((row) => [row.shortHaul, row.mediumHaul, row.longHaul]);
  const maxRate = niceRateMax(Math.max(0, ...values));
  return {
    dates: sorted.map((row) => row.effectiveFrom),
    shortHaul: sorted.map((row) => row.shortHaul),
    mediumHaul: sorted.map((row) => row.mediumHaul),
    longHaul: sorted.map((row) => row.longHaul),
    maxRate,
    ticks: [0, round2(maxRate / 2), maxRate],
  };
}

/**
 * The fuel row in effect on `date` for one airline. Mirrors `fuelRateFor`:
 * the latest row on or before the date, falling back to the earliest row when
 * the whole table starts later. Used by the "其他費用" fuel-formula preview.
 */
export function fuelRowFor(
  rows: FuelRateRow[],
  airline: string,
  date: string,
): FuelRateRow | null {
  const list = sortFuelRows(rows.filter((row) => row.airline === airline));
  if (list.length === 0) return null;
  const applicable = list.filter((row) => row.effectiveFrom <= date);
  return applicable.length > 0 ? applicable[applicable.length - 1]! : list[0]!;
}

export interface FuelChange {
  /** Value of the previous record (null for the first one). */
  previous: number | null;
  /** Percentage change vs `previous`, one decimal (null = cannot be expressed). */
  percent: number | null;
}

/**
 * Month-over-month change for one series: the previous effective date is the
 * baseline (fuel surcharges are usually announced monthly). The first record and
 * a zero baseline have no percentage; `0 → 0` counts as 0%.
 */
export function changeFromPrevious(values: number[], index: number): FuelChange {
  const current = values[index];
  const previous = index > 0 ? values[index - 1] : undefined;
  if (current === undefined || previous === undefined) return { previous: null, percent: null };
  if (previous === 0) return { previous, percent: current === 0 ? 0 : null };
  return { previous, percent: Math.round(((current - previous) / previous) * 1000) / 10 };
}
