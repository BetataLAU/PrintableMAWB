import { describe, expect, it } from 'vitest';
import { buildDisplay, buildMawb } from '../src/shared/buildMawb';
import { CARRIERS } from '../src/shared/rules/carriers';
import { resolveRules, templateFor } from '../src/shared/settings/resolve';
import { carrierKey, padPrefix, seedSettings, splitCarrierName } from '../src/shared/settings/seed';
import type { FlightRow, ListingBlock } from '../src/shared/types';

const NOW = '2026-10-22T00:00:00.000Z';
const settings = seedSettings(NOW);

const row: FlightRow = {
  rowNumber: 2,
  mawb: '15712345675',
  destination: 'STN',
  flightNo: 'QR8415',
  flightDate: '2026-10-19',
  pieces: 120,
  grossWeight: 2400,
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

function listing(type: string): ListingBlock {
  return {
    mawb: row.mawb,
    totalPieces: 1,
    totalWeight: 2400,
    cbm: 17.15,
    firstType: type,
    lines: [],
  };
}

describe('seedSettings', () => {
  it('creates one airline and one default template per legacy carrier', () => {
    expect(Object.keys(settings.airlines)).toHaveLength(Object.keys(CARRIERS).length);
    expect(Object.keys(settings.templates)).toHaveLength(Object.keys(CARRIERS).length);
    for (const key of Object.keys(CARRIERS)) {
      const prefix = padPrefix(key);
      expect(settings.airlines[prefix]?.defaultTemplate).toBe(`tpl_${prefix}`);
      expect(settings.templates[`tpl_${prefix}`]?.prefix).toBe(prefix);
    }
  });

  it('splits the printed airline name and address', () => {
    expect(splitCarrierName('ONE AIR LTD\nADDR 1\nADDR 2')).toEqual({
      name: 'ONE AIR LTD',
      address: 'ADDR 1\nADDR 2',
    });
    expect(splitCarrierName('QATAR AIRWAYS')).toEqual({ name: 'QATAR AIRWAYS', address: '' });
  });

  it('seeds the well-known 2-letter airline codes and leaves unknown ones empty', () => {
    expect(settings.airlines['157']?.code).toBe('QR');
    expect(settings.airlines['233']?.code).toBe('5Y');
    expect(settings.airlines['933']?.code).toBe('KZ');
    expect(settings.airlines['223']?.code).toBe('');
  });

  it('keeps the issuing carrier RA code and moves the signature company to the template', () => {
    const id = carrierKey('AIR GLOBAL LIMITED / HKG');
    expect(settings.issuingCarriers[id]?.raCode).toBe('RA20371');
    expect(settings.issuingCarriers[id]?.name).toBe('AIR GLOBAL LIMITED');
    expect(settings.issuingCarriers[id]?.city).toBe('HKG');
    expect(settings.templates['tpl_157']?.signatureCompany).toBe(
      'RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD.',
    );
  });

  it('shares one charge profile between airlines with identical rules', () => {
    expect(settings.templates['tpl_223']?.chargeProfile).toBe(
      settings.templates['tpl_317']?.chargeProfile,
    );
    expect(settings.templates['tpl_157']?.chargeProfile).not.toBe(
      settings.templates['tpl_223']?.chargeProfile,
    );
  });

  it('seeds destinations and the IATA rates (null rates stay unset)', () => {
    expect(settings.destinations.STN?.name).toBe('STANSTED');
    expect(settings.rates.iata.STN).toEqual({ n: 66.74 });
    expect(settings.rates.iata.MIA).toBeUndefined();
    expect(settings.rates.editable).toEqual({});
  });
});


describe('resolveRules', () => {
  it('reproduces the legacy carrier table for every prefix', () => {
    for (const [key, carrier] of Object.entries(CARRIERS)) {
      const prefix = padPrefix(key);
      const rules = resolveRules(settings, `tpl_${prefix}`, 'STN');
      expect(rules?.airlineName, prefix).toBe(carrier.carrierName);
      expect(rules?.issuingCarrier, prefix).toBe(carrier.issuingCarrier);
      expect(rules?.iataCode, prefix).toBe(carrier.iataCode);
      expect(rules?.iataAccount, prefix).toBe(carrier.iataAccount);
    }
  });

  it('keeps the 488 signature and prepaid overrides', () => {
    const rules = resolveRules(settings, 'tpl_488', 'STN');
    expect(rules?.signatureCompany).toBe('AIR GLOBAL LIMITED');
    expect(rules?.prepaidStatement).toBe('*FREIGHT PREPAID*');
  });

  it('resolves the destination name and TACT breaks', () => {
    expect(resolveRules(settings, 'tpl_157', 'STN')).toMatchObject({
      destinationName: 'STANSTED',
      tact: { n: 66.74 },
      rateClass: 'Q',
    });
    expect(resolveRules(settings, 'tpl_157', 'MIA')?.tact).toEqual({});
    expect(resolveRules(settings, 'tpl_157', 'ZZZ')).toMatchObject({
      destinationName: '',
      tact: {},
    });
  });

  it('uses template rate overrides before the IATA rate', () => {
    const custom = structuredClone(settings);
    custom.templates['tpl_157']!.rateOverrides = { STN: { n: 70 } };
    expect(resolveRules(custom, 'tpl_157', 'STN')?.tact).toEqual({ n: 70 });
    expect(resolveRules(custom, 'tpl_157', 'LHR')?.tact).toEqual({ n: 66.74 });
  });

  it('keeps the per-prefix behaviour switches', () => {
    expect(resolveRules(settings, 'tpl_233', 'STN')).toMatchObject({
      freightMode: 'asArranged',
      otherChargesMode: 'asArranged',
      chargeableWeight: 'declaredIfHigher',
    });
    expect(resolveRules(settings, 'tpl_485', 'STN')).toMatchObject({
      freightMode: 'asArranged',
      otherChargesMode: 'amount',
    });
    expect(resolveRules(settings, 'tpl_157', 'STN')).toMatchObject({
      freightMode: 'rate',
      chargeableWeight: 'ceilHalfKg',
      executedDate: 'flightDate',
    });
    expect(resolveRules(settings, 'tpl_071', 'STN')?.tcRate).toEqual({ normal: 1.5, bulk: 1.7 });
    expect(resolveRules(settings, 'tpl_157', 'STN')?.tcRate).toEqual({ normal: 1.48, bulk: 1.68 });
  });

  it('falls back to the airline default template', () => {
    expect(templateFor(settings, '157')?.id).toBe('tpl_157');
    expect(templateFor(settings, '157', 'tpl_223')?.id).toBe('tpl_223');
    expect(templateFor(settings, '999')).toBeNull();
    expect(resolveRules(settings, 'tpl_999', 'STN')).toBeNull();
  });
});

describe('buildMawb with resolved rules', () => {
  const rulesFor = (prefix: string) => resolveRules(settings, `tpl_${prefix}`, 'STN') ?? undefined;

  it('prints AS ARRANGED for 233 including the totals', () => {
    const doc = buildMawb({ ...row, mawb: '23312345675' }, listing('P'), {
      rules: rulesFor('233'),
      today: '2026-10-22',
    });
    expect(doc.freightText).toBe('AS ARRANGED');
    expect(doc.totalOtherText).toBe('AS ARRANGED');
    expect(doc.totalPrepaidText).toBe('AS ARRANGED');
    expect(doc.rate).toBeNull();
  });

  it('keeps 485 other charges numeric but prepaid AS ARRANGED', () => {
    const doc = buildMawb({ ...row, mawb: '48512345675' }, listing('P'), {
      rules: rulesFor('485'),
      today: '2026-10-22',
    });
    expect(doc.totalOther).not.toBeNull();
    expect(doc.totalPrepaidText).toBe('AS ARRANGED');
  });

  it('uses declared weight for 233 when it is higher than the gross weight', () => {
    const doc = buildMawb(
      { ...row, mawb: '23312345675', chargeableWeight: 3000 },
      null,
      { rules: rulesFor('233'), today: '2026-10-22' },
    );
    expect(doc.chargeableWeight).toBe(3000);
  });

  it('rounds 157 chargeable weight up to 0.5 kg', () => {
    const doc = buildMawb(
      { ...row, chargeableWeight: 2401.2 },
      null,
      { rules: rulesFor('157'), today: '2026-10-22' },
    );
    expect(doc.chargeableWeight).toBe(2401.5);
  });

  it('prints the template prepaid statement and executed date', () => {
    const doc = buildMawb({ ...row, mawb: '48812345675' }, listing('P'), {
      rules: rulesFor('488'),
      today: '2026-10-22',
    });
    const display = buildDisplay(doc);
    expect(display.prepaidStatement).toBe('*FREIGHT PREPAID*');
    expect(display.signatureCompany).toBe('AIR GLOBAL LIMITED');
    expect(display.executedDate).toBe('22 Oct 2026');
  });

  it('uses the flight date for 157', () => {
    const doc = buildMawb(row, listing('P'), { rules: rulesFor('157'), today: '2026-10-22' });
    expect(buildDisplay(doc).executedDate).toBe('19 Oct 2026');
  });
});

