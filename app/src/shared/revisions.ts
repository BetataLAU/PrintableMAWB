/** Revision selection shared by storage, the audit tools and the web client. */

export interface RevisionLike {
  rev: number;
  /** Set when the revision is voided; the file stays on disk for audit. */
  voidedAt?: string;
}

/** Latest revision that has not been voided (null when all are voided). */
export function activeRevision<T extends RevisionLike>(records: T[] | undefined): T | null {
  if (!records || records.length === 0) return null;
  for (let index = records.length - 1; index >= 0; index -= 1) {
    const record = records[index];
    if (record && !record.voidedAt) return record;
  }
  return null;
}

/** Highest rev number ever issued; voiding does not free the number. */
export function highestRevision(records: RevisionLike[] | undefined): number {
  if (!records || records.length === 0) return 0;
  return records[records.length - 1]?.rev ?? 0;
}
