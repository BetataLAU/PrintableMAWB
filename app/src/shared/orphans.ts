import { formatMawb } from './mawbNumber';
import { activeRevision, type RevisionLike } from './revisions';

/** A MAWB that still has stored data but is no longer in the flight plan. */
export interface OrphanMawb {
  mawb: string;
  digits: string;
  /** Latest non-voided revision, 0 when none. */
  rev: number;
  hasOverrides: boolean;
}

export interface OrphanSource {
  rows: { mawb: string }[];
  revisions: Record<string, RevisionLike[]>;
  overrides: Record<string, unknown>;
  listing: Record<string, unknown>;
}

/**
 * Re-uploading a flight plan replaces the rows but keeps old revisions and
 * overrides. Those MAWBs are reported here instead of being silently lost:
 * their files stay on disk and are excluded from the ZIP (which follows rows).
 */
export function findOrphanMawbs(lot: OrphanSource): OrphanMawb[] {
  const current = new Set(lot.rows.map((row) => row.mawb));
  const keys = new Set([
    ...Object.keys(lot.revisions),
    ...Object.keys(lot.overrides),
    ...Object.keys(lot.listing),
  ]);
  return [...keys]
    .filter((digits) => !current.has(digits))
    .map((digits) => ({
      mawb: formatMawb(digits),
      digits,
      rev: activeRevision(lot.revisions[digits])?.rev ?? 0,
      hasOverrides: Boolean(lot.overrides[digits]),
    }))
    .sort((a, b) => a.digits.localeCompare(b.digits));
}
