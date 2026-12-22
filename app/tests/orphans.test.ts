import { describe, expect, it } from 'vitest';
import { findOrphanMawbs } from '../src/shared/orphans';

describe('findOrphanMawbs', () => {
  const lot = {
    rows: [{ mawb: '15769001925' }],
    revisions: {
      '15769001925': [{ rev: 1 }],
      '15769001999': [{ rev: 1 }, { rev: 2, voidedAt: '2026-10-18T00:00:00.000Z' }],
    },
    overrides: { '15769001999': { shipper: 'X' } },
    listing: { '15769001888': {} },
  };

  it('reports stored MAWBs that left the flight plan', () => {
    const orphans = findOrphanMawbs(lot);
    expect(orphans.map((item) => item.mawb)).toEqual(['157-69001888', '157-69001999']);
  });

  it('uses the latest non-voided revision and keeps override flags', () => {
    const target = findOrphanMawbs(lot).find((item) => item.digits === '15769001999');
    expect(target).toMatchObject({ rev: 1, hasOverrides: true });
  });

  it('returns nothing when every MAWB is still in the flight plan', () => {
    expect(
      findOrphanMawbs({
        ...lot,
        revisions: { '15769001925': [{ rev: 1 }] },
        overrides: {},
        listing: {},
      }),
    ).toEqual([]);
  });
});
