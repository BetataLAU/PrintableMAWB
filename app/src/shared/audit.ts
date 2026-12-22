import { assembleMawb } from './assemble';
import { formatMawb } from './mawbNumber';
import { describeFlightPlanIssues } from './validation';
import type { FlightRow, ListingBlock, MawbDisplay } from './types';

/** The subset of a stored LOT the audit needs (LotRecord satisfies it). */
export interface AuditLotInput {
  id: string;
  label: string;
  flightNo: string;
  flightDate: string;
  source: { flightPlan: string; listing: string | null };
  rows: FlightRow[];
  listing: Record<string, ListingBlock>;
  overrides: Record<string, Partial<MawbDisplay>>;
  revisions: Record<string, { rev: number }[]>;
}

export interface AuditedMawb {
  mawb: string;
  digits: string;
  destination: string;
  pieces: number;
  grossWeight: number;
  hasListing: boolean;
  rev: number;
  warnings: string[];
  /** Set when the rules could not build this MAWB at all. */
  error?: string;
}

export interface WarningGroup {
  message: string;
  count: number;
  mawbs: string[];
}

export interface LotAudit {
  lot: { id: string; label: string; flightNo: string; flightDate: string };
  totals: {
    mawbs: number;
    withListing: number;
    withOverrides: number;
    generated: number;
    withWarnings: number;
    warningCount: number;
    failed: number;
  };
  mawbs: AuditedMawb[];
  groups: WarningGroup[];
}

function latestRev(revisions: { rev: number }[] | undefined): number {
  if (!revisions || revisions.length === 0) return 0;
  return revisions[revisions.length - 1]?.rev ?? 0;
}

function dataWarnings(row: FlightRow): string[] {
  const description = describeFlightPlanIssues(row);
  return description ? [description] : [];
}

function auditRow(lot: AuditLotInput, row: FlightRow): AuditedMawb {
  const digits = row.mawb;
  const base: AuditedMawb = {
    mawb: formatMawb(digits),
    digits,
    destination: row.destination,
    pieces: row.pieces,
    grossWeight: row.grossWeight,
    hasListing: Boolean(lot.listing[digits]),
    rev: latestRev(lot.revisions[digits]),
    warnings: [],
  };
  try {
    const { warnings } = assembleMawb(
      row,
      lot.listing[digits] ?? null,
      lot.overrides[digits] ?? {},
    );
    return { ...base, warnings: [...dataWarnings(row), ...warnings] };
  } catch (error) {
    return { ...base, warnings: dataWarnings(row), error: (error as Error).message };
  }
}

function groupWarnings(mawbs: AuditedMawb[]): WarningGroup[] {
  const groups = new Map<string, string[]>();
  for (const mawb of mawbs) {
    for (const warning of mawb.warnings) {
      const list = groups.get(warning) ?? [];
      list.push(mawb.mawb);
      groups.set(warning, list);
    }
  }
  return [...groups.entries()]
    .map(([message, list]) => ({ message, count: list.length, mawbs: list }))
    .sort((a, b) => b.count - a.count || a.message.localeCompare(b.message));
}

/** Builds every MAWB and collects the warnings without touching the disk. */
export function auditLot(lot: AuditLotInput): LotAudit {
  const mawbs = lot.rows.map((row) => auditRow(lot, row));
  return {
    lot: {
      id: lot.id,
      label: lot.label,
      flightNo: lot.flightNo,
      flightDate: lot.flightDate,
    },
    totals: {
      mawbs: mawbs.length,
      withListing: mawbs.filter((item) => item.hasListing).length,
      withOverrides: Object.keys(lot.overrides).length,
      generated: mawbs.filter((item) => item.rev > 0).length,
      withWarnings: mawbs.filter((item) => item.warnings.length > 0 || item.error).length,
      warningCount: mawbs.reduce((total, item) => total + item.warnings.length, 0),
      failed: mawbs.filter((item) => item.error).length,
    },
    mawbs,
    groups: groupWarnings(mawbs),
  };
}
