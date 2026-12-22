import { describe, expect, it } from 'vitest';
import { buildMawb } from '../src/shared/buildMawb';
import { resolveRules } from '../src/shared/settings/resolve';
import { seedSettings } from '../src/shared/settings/seed';
import { hasTactRate, pickTact, tactBreaks } from '../src/shared/settings/tact';
import type { FlightRow } from '../src/shared/types';

const NOW = '2026-10-22T00:00:00.000Z';
const settings = seedSettings(NOW);

const row: FlightRow = {
  rowNumber: 2,
  mawb: '18012345675',
  destination: 'STN',
  flightNo: 'QR8415',
  flightDate: '2026-10-19',
  pieces: 120,
  grossWeight: 40,
  cbm: 17.15,
  chargeableWeight: null,
  shipper: 'RICH-SALE INTERNATIONAL',
  consignee: 'DFS WORLDWIDE',
  handlingInfo: 'TOTAL: (120) PACKAGES ONLY.',
  specialInstructions: '',
  notify: 'SAME AS CNEE',
  marks: '/',
  commodity: 'SPEAKER',
};

describe('tactBreaks / hasTactRate', () => {
  it('lists only the breaks that have a rate', () => {
    expect(tactBreaks({})).toEqual([]);
    expect(tactBreaks({ min: 300 })).toEqual([]);
    expect(tactBreaks({ n: 60, kg100: 50 })).toEqual([
      { minWeight: 0, rate: 60 },
      { minWeight: 100, rate: 50 },
    ]);
  });

  it('treats 0 / missing values as not configured', () => {
    expect(hasTactRate({})).toBe(false);
    expect(hasTactRate({ n: 0 })).toBe(false);
    expect(hasTactRate({ min: 250 })).toBe(true);
    expect(hasTactRate({ kg45: 60 })).toBe(true);
  });
});

describe('pickTact', () => {
  it('returns null when nothing is filled in', () => {
    expect(pickTact({}, 100)).toBeNull();
    expect(pickTact(null, 100)).toBeNull();
  });

  it('keeps the legacy single flat rate (no break logic, default class)', () => {
    expect(pickTact({ n: 66.74 }, 1710)).toEqual({
      rate: 66.74,
      rateClass: null,
      chargeWeight: 1710,
      freight: 114125.4,
      minimum: false,
    });
  });

  it('lets MIN take over a single N rate when the freight is lower', () => {
    expect(pickTact({ n: 60, min: 300 }, 30)).toMatchObject({
      rateClass: null,
      rate: 60,
      freight: 1800,
    });
    expect(pickTact({ n: 60, min: 300 }, 2)).toMatchObject({
      rateClass: 'M',
      rate: 300,
      freight: 300,
    });
  });

  it('uses N below 45 kg and Q from 45 kg', () => {
    const rates = { min: 300, n: 60, kg45: 60 };
    expect(pickTact(rates, 30)).toMatchObject({ rateClass: 'N', rate: 60, freight: 1800 });
    expect(pickTact(rates, 60)).toMatchObject({
      rateClass: 'Q',
      rate: 60,
      chargeWeight: 60,
      freight: 3600,
    });
  });

  it('charges as the next break when that is cheaper (as weight)', () => {
    expect(pickTact({ min: 300, n: 100, kg45: 50 }, 40)).toEqual({
      rate: 50,
      rateClass: 'Q',
      chargeWeight: 45,
      freight: 2250,
      minimum: false,
    });
  });

  it('keeps the actual weight when the next break is not cheaper', () => {
    expect(pickTact({ n: 100, kg45: 95 }, 40)).toMatchObject({
      rateClass: 'N',
      rate: 100,
      chargeWeight: 40,
      freight: 4000,
    });
  });

  it('applies the minimum charge when it is higher', () => {
    expect(pickTact({ min: 300, n: 100, kg45: 50 }, 2)).toEqual({
      rate: 300,
      rateClass: 'M',
      chargeWeight: 2,
      freight: 300,
      minimum: true,
    });
  });

  it('only uses MIN when no break is filled in', () => {
    expect(pickTact({ min: 250 }, 10)).toMatchObject({ rateClass: 'M', freight: 250 });
  });

  it('ignores empty optional breaks', () => {
    expect(pickTact({ n: 60, kg45: 55, kg100: 50 }, 250)).toMatchObject({
      rateClass: 'Q',
      rate: 50,
      chargeWeight: 250,
      freight: 12500,
    });
  });

  it('jumps to 300+ when filling that break is cheaper', () => {
    const rates = { n: 60, kg45: 55, kg100: 50, kg300: 45 };
    expect(pickTact(rates, 280)).toMatchObject({
      rateClass: 'Q',
      rate: 45,
      chargeWeight: 300,
      freight: 13500,
    });
  });

  it('uses 500+ for heavy shipments', () => {
    const rates = { n: 60, kg45: 55, kg100: 50, kg300: 45, kg500: 40 };
    expect(pickTact(rates, 700)).toMatchObject({ rateClass: 'Q', rate: 40, freight: 28000 });
  });

  it('starts from the lowest break when N is missing', () => {
    expect(pickTact({ kg45: 60 }, 10)).toMatchObject({
      rateClass: 'Q',
      rate: 60,
      chargeWeight: 45,
      freight: 2700,
    });
  });
});

describe('buildMawb with TACT breaks', () => {
  const rulesFor = (prefix: string) => resolveRules(settings, `tpl_${prefix}`, 'STN')!;

  it('keeps the legacy flat rate and the configured rate class', () => {
    const doc = buildMawb({ ...row, grossWeight: 1710 }, null, {
      rules: rulesFor('180'),
      today: '2026-10-22',
    });
    expect(doc.rateClass).toBe('Q');
    expect(doc.rate).toBe(66.74);
    expect(doc.chargeableWeight).toBe(1710);
    expect(doc.freightAmount).toBe(114125.4);
  });

  it('prints the as-weight, the 45+ rate and the matching charge', () => {
    const doc = buildMawb({ ...row, grossWeight: 40 }, null, {
      rules: { ...rulesFor('180'), tact: { min: 300, n: 100, kg45: 50 } },
      today: '2026-10-22',
    });
    expect(doc.rateClass).toBe('Q');
    expect(doc.chargeableWeight).toBe(45);
    expect(doc.rate).toBe(50);
    expect(doc.freightAmount).toBe(2250);
  });

  it('prints the minimum charge with class M', () => {
    const doc = buildMawb({ ...row, grossWeight: 2 }, null, {
      rules: { ...rulesFor('180'), tact: { min: 300, n: 100 } },
      today: '2026-10-22',
    });
    expect(doc.rateClass).toBe('M');
    expect(doc.rate).toBe(300);
    expect(doc.chargeableWeight).toBe(2);
    expect(doc.freightAmount).toBe(300);
  });
});
