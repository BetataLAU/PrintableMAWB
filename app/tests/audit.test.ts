import { describe, expect, it } from 'vitest';
import { auditLot, type AuditLotInput } from '../src/shared/audit';
import {
  describeFlightPlanIssues,
  findFlightPlanIssues,
  isFlightPlanRowComplete,
} from '../src/shared/validation';
import type { FlightRow, ListingBlock } from '../src/shared/types';

function flightRow(mawb: string, rowNumber = 1): FlightRow {
  return {
    rowNumber,
    mawb,
    destination: 'STN',
    flightNo: 'QR8423',
    flightDate: '2026-10-16',
    pieces: 124,
    grossWeight: 1710,
    cbm: 12.32,
    chargeableWeight: null,
    shipper: '4PX EXPRESS CO., LTD',
    consignee: 'DFS WORLDWIDE',
    handlingInfo: 'TOTAL: (124) PACKAGES ONLY.',
    specialInstructions: '',
    notify: 'SAME AS CNEE',
    marks: '/',
    commodity: 'SPEAKER(851981)',
  };
}

const listing: ListingBlock = {
  mawb: '15769001925',
  totalPieces: 1,
  totalWeight: 1710,
  cbm: 12.32,
  firstType: 'P',
  lines: [
    {
      mawb: '15769001925',
      destination: 'STN',
      pieces: 124,
      weight: 1710,
      cbm: 12.32,
      type: 'P',
      uld: 'PMC88203QR',
      contour: 'H3',
      remark: '',
    },
  ],
};

function makeLot(rows: FlightRow[]): AuditLotInput {
  return {
    id: 'QR8415_2026-10-19',
    label: 'QR8415/19-OCT',
    flightNo: 'QR8415',
    flightDate: '2026-10-19',
    source: { flightPlan: 'flight.xlsx', listing: 'listing.xlsx' },
    rows,
    listing: { '15769001925': listing },
    overrides: { '15769001925': { shipper: '香港 CAINIAO' } },
    revisions: { '15769001925': [{ rev: 1 }, { rev: 2 }] },
  };
}

describe('flight plan row completeness', () => {
  it('lists the fields that are still missing', () => {
    const blank = flightRow('15769001925');
    blank.pieces = 0;
    blank.grossWeight = 0;
    blank.shipper = '';
    blank.consignee = '';
    expect(findFlightPlanIssues(blank)).toEqual(['Shipper', 'Consignee', '件數', '毛重']);
    expect(isFlightPlanRowComplete(blank)).toBe(false);
    expect(describeFlightPlanIssues(blank)).toContain('航班表資料不完整');
    expect(describeFlightPlanIssues(flightRow('15769001925'))).toBeNull();
  });

  it('accepts a fully filled row', () => {
    expect(isFlightPlanRowComplete(flightRow('15769001925'))).toBe(true);
  });
});

describe('auditLot', () => {
  const audit = auditLot(makeLot([flightRow('15769001925'), flightRow('15769001936', 2)]));

  it('summarises the lot totals', () => {
    expect(audit.totals).toMatchObject({
      mawbs: 2,
      withListing: 1,
      withOverrides: 1,
      generated: 1,
      failed: 0,
    });
    expect(audit.totals.withWarnings).toBe(2);
    expect(audit.mawbs[0]).toMatchObject({ mawb: '157-69001925', rev: 2, hasListing: true });
    expect(audit.mawbs[1]).toMatchObject({ mawb: '157-69001936', rev: 0, hasListing: false });
  });

  it('groups warnings by message with the affected MAWBs', () => {
    const listingGroup = audit.groups.find((group) => group.message.includes('LISTING 找不到'));
    expect(listingGroup).toMatchObject({ count: 1, mawbs: ['157-69001936'] });

    const encodingGroup = audit.groups.find((group) => group.message.includes('不支援字元'));
    expect(encodingGroup).toMatchObject({ count: 1, mawbs: ['157-69001925'] });
  });

  it('flags rows that are not fully filled in yet', () => {
    const blank = flightRow('15769001925', 3);
    blank.pieces = 0;
    blank.grossWeight = 0;
    blank.shipper = '';
    blank.consignee = '';
    const result = auditLot(makeLot([blank]));
    expect(result.mawbs[0]?.warnings[0]).toContain('航班表資料不完整');
    expect(result.mawbs[0]?.warnings[0]).toContain('Shipper');
    expect(result.mawbs[0]?.warnings[0]).toContain('毛重');
  });

  it('keeps building even when a prefix has no rule', () => {
    const broken = auditLot(makeLot([flightRow('99969001925')]));
    expect(broken.totals.failed).toBe(1);
    expect(broken.mawbs[0]?.error).toContain('未支援的航空公司');
  });
});
