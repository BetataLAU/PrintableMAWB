import { describe, expect, it } from 'vitest';
import { buildDisplay, buildMawb } from '../src/shared/buildMawb';
import type { FlightRow, ListingBlock } from '../src/shared/types';

const row: FlightRow = {
  rowNumber: 1,
  mawb: '15769001925',
  destination: 'STN',
  flightNo: 'QR8423',
  flightDate: '2026-10-16',
  pieces: 124,
  grossWeight: 1710,
  cbm: 12.32,
  chargeableWeight: null,
  shipper:
    '4PX EXPRESS CO., LTD\nG/F, NO.167-169 HOI BUN ROAD, KWUN TONG KOWLOON HONGKONG 2977 2900',
  consignee:
    'DFS WORLDWIDE\nUnit 7, Marlin Park, Central Way, Feltham, London, TW14 0XD BADGE: DNZ BI: ERX +44 208 867 0904 EORI GB979822356000',
  handlingInfo: 'TOTAL: (124) PACKAGES ONLY.\nBUP DO NOT BREAKDOWN.\nNO S.W.P.M.',
  specialInstructions: '',
  notify: 'SAME AS CNEE',
  marks: '/',
  commodity:
    'SPEAKER(851981),DRESS(610442),Eye cream(330499)/ NOT RESTRICTED,WITHOUT BATTERY  LIGHT(851220),( 46 CTNS LITHIUM ION BATTERY IN COMPLIANCE WITH SECTION II OF PI967 )',
};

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

describe('buildMawb (157 / QR sample)', () => {
  const document = buildMawb(row, listing, { today: '2026-10-16' });
  const display = buildDisplay(document);

  it('uses listing pieces for the piece count but flight plan pieces for SLAC', () => {
    expect(display.pieces).toBe('1');
    expect(display.slac).toBe('(124)(BUP)');
    expect(display.grossWeight).toBe('1710.0K');
    expect(display.chargeableWeight).toBe('1710.0K');
  });

  it('prints the commodity column verbatim instead of rewriting it', () => {
    const raw = buildMawb({ ...row, commodity: 'CLOTHES' }, listing, { today: '2026-10-16' });
    expect(buildDisplay(raw).commodity).toBe('CLOTHES\n12.32CBM');
  });

  it('computes freight and other charges', () => {
    expect(display.rate).toBe('HKD 66.74');
    expect(display.freightTotal).toBe('HKD 114,125.40');
    expect(display.agent1Amount).toBe('HKD 42.00');
    expect(display.agent2Amount).toBe('HKD 23.50');
    expect(display.agent3Amount).toBe('HKD 570.00');
    expect(display.carrier1Amount).toBe('HKD 2,530.80');
    expect(display.carrier2Amount).toBe('HKD 7,233.30');
    expect(display.carrier3Amount).toBe('HKD 4,275.00');
    expect(display.totalOther).toBe('HKD 14,674.60');
    expect(display.totalPrepaid).toBe('HKD 128,800.00');
  });

  it('keeps the handling info verbatim and builds the loading block', () => {
    expect(display.handling).toBe('TOTAL: (124) PACKAGES ONLY.\nBUP DO NOT BREAKDOWN.\nNO S.W.P.M.');
    expect(display.loadingHeading).toBe('LOADING INFO:');
    expect(display.loading).toBe('ALL LOADED ONTO PMC88203QR / H3 (PREPACK)');
    expect(display.commodity.endsWith('12.32CBM')).toBe(true);
  });

  it('uses the flight date for 157 executed date', () => {
    expect(display.executedDate).toBe('16 Oct 2026');
    expect(display.raCode).toBe('RA20371');
  });
});

describe('buildMawb special cases', () => {
  it('marks 233 (Atlas Air) as AS ARRANGED', () => {
    const document = buildMawb({ ...row, mawb: '23312345678' }, null, { today: '2026-10-16' });
    expect(document.freightText).toBe('AS ARRANGED');
    expect(document.totalPrepaidText).toBe('AS ARRANGED');
  });

  it('throws for an unknown prefix', () => {
    expect(() => buildMawb({ ...row, mawb: '99912345670' }, null)).toThrow(/prefix/u);
  });
});
