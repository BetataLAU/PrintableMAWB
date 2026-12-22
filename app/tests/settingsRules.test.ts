import { describe, expect, it } from 'vitest';
import { buildDisplay, buildMawb } from '../src/shared/buildMawb';
import { migrateSettings } from '../src/shared/settings/migrate';
import { fuelRateFor, resolveRules } from '../src/shared/settings/resolve';
import { carrierKey, seedSettings } from '../src/shared/settings/seed';
import type { ChargeProfileSettings, Settings } from '../src/shared/settings/types';
import { validateSettings } from '../src/shared/settings/validate';
import type { FlightRow, ListingBlock } from '../src/shared/types';

const NOW = '2026-10-22T00:00:00.000Z';

const ROW: FlightRow = {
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
  notify: '/',
  marks: '/',
  commodity: 'SPEAKER',
};

function listing(type: string): ListingBlock {
  return {
    mawb: ROW.mawb,
    totalPieces: 1,
    totalWeight: 2400,
    cbm: 17.15,
    firstType: type,
    lines: [],
  };
}

const PROFILE: ChargeProfileSettings = {
  label: 'terminal + fuel + security',
  agent: [
    { label: 'TC', formula: { kind: 'grossWeight', rate: 1.48 } },
    { label: 'FUEL', formula: { kind: 'fuel' } },
    {
      label: 'SC',
      formula: {
        kind: 'security',
        rate: 0.5,
        asStatement: false,
        statement: 'WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD {rate}',
      },
    },
  ],
  carrier: [null, null, null],
};

function customSettings(): Settings {
  const settings = seedSettings(NOW);
  settings.chargeProfiles['cp_test'] = structuredClone(PROFILE);
  settings.templates['tpl_157']!.chargeProfile = 'cp_test';
  settings.fuel = [
    {
      id: 'fuel_1',
      airline: '157',
      effectiveFrom: '2026-09-01',
      shortHaul: 1,
      mediumHaul: 2,
      longHaul: 2.5,
    },
    {
      id: 'fuel_2',
      airline: '157',
      effectiveFrom: '2026-10-01',
      shortHaul: 1.2,
      mediumHaul: 2.2,
      longHaul: 3,
    },
  ];
  return settings;
}

describe('prefix padding and carrier composition', () => {
  it('pads 2-digit legacy prefixes with a leading zero', () => {
    const settings = seedSettings(NOW);
    expect(settings.airlines['065']).toBeTruthy();
    expect(settings.airlines['65']).toBeUndefined();
    expect(settings.templates['tpl_071']).toBeTruthy();
    expect(settings.airlines['065']?.defaultTemplate).toBe('tpl_065');
  });

  it('builds "COMPANY / CITY" for the issuing carrier', () => {
    const rules = resolveRules(seedSettings(NOW), 'tpl_157', 'STN');
    expect(rules?.issuingCarrier).toBe('AIR GLOBAL LIMITED / HKG');
  });

  it('now recognises 065 MAWB numbers', () => {
    const doc = buildMawb({ ...ROW, mawb: '06512345675' }, null, { today: '2026-10-22' });
    expect(doc.carrier.name).toContain('SAUDI ARABIAN AIRLINES');
  });
});

describe('fuel surcharge table', () => {
  const settings = customSettings();

  it('uses the latest row on or before the flight date', () => {
    expect(fuelRateFor(settings, '157', '2026-10-19', 'long')).toBe(3);
    expect(fuelRateFor(settings, '157', '2026-09-15', 'long')).toBe(2.5);
  });

  it('falls back to the earliest row when all rows start later', () => {
    expect(fuelRateFor(settings, '157', '2026-01-01', 'long')).toBe(2.5);
  });

  it('picks the column from the destination haul', () => {
    expect(fuelRateFor(settings, '157', '2026-10-19', 'short')).toBe(1.2);
    expect(fuelRateFor(settings, '157', '2026-10-19', 'medium')).toBe(2.2);
    expect(fuelRateFor(settings, '157', '2026-10-19', 'long')).toBe(3);
  });

  it('returns null when the airline has no rows', () => {
    expect(fuelRateFor(settings, '233', '2026-10-19', 'long')).toBeNull();
  });
});

describe('other charge formulas', () => {
  const settings = customSettings();
  const rules = resolveRules(settings, 'tpl_157', 'STN', ROW.flightDate)!;

  it('computes G.W. and C.W. separately and uses the fuel rate', () => {
    const doc = buildMawb({ ...ROW, chargeableWeight: 3000 }, null, {
      rules,
      today: '2026-10-22',
    });
    expect(doc.chargeableWeight).toBe(3000);
    expect(doc.grossWeight).toBe(2400);
    expect(doc.agentCharges[0]?.value).toBe(3552);
    expect(doc.agentCharges[1]?.value).toBe(9000);
    expect(doc.agentCharges[2]?.value).toBe(1500);
  });

  it('prints the security sentence and suppresses the P51 statement when enabled', () => {
    const statementSettings = customSettings();
    const profile = statementSettings.chargeProfiles['cp_test']!;
    profile.agent[2] = {
      label: 'SC',
      formula: {
        kind: 'security',
        rate: 2.5,
        asStatement: true,
        statement: 'WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD {rate}',
      },
    };
    profile.statement = 'P51 STATEMENT';
    const statementRules = resolveRules(statementSettings, 'tpl_157', 'STN', ROW.flightDate)!;
    const doc = buildMawb(ROW, listing('P'), { rules: statementRules, today: '2026-10-22' });
    const display = buildDisplay(doc);
    expect(display.securityStatement).toBe('WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD 2.5');
    expect(doc.agentCharges[2]?.amount).toBe('');
    expect(display.chargeStatement).toBe('');
  });

  it('warns when a fuel line has no matching rate', () => {
    const noFuel = customSettings();
    noFuel.fuel = [];
    const noFuelRules = resolveRules(noFuel, 'tpl_157', 'STN', ROW.flightDate)!;
    const doc = buildMawb(ROW, listing('P'), { rules: noFuelRules, today: '2026-10-22' });
    expect(doc.warnings.join(' ')).toContain('找不到燃油價格');
  });
});

describe('migrateSettings', () => {
  it('upgrades an older settings file without losing values', () => {
    const settings = seedSettings(NOW);
    const carrierId = carrierKey('AIR GLOBAL LIMITED / HKG');
    const legacy = JSON.parse(JSON.stringify(settings)) as Settings & {
      fuel?: unknown;
    };

    legacy.airlines['65'] = { ...settings.airlines['065']!, prefix: '65' };
    delete legacy.airlines['065'];
    legacy.templates['tpl_065']!.prefix = '65';
    legacy.templates['tpl_065']!.label = '65 + WORLDWIDE PARTNER LOGISTICS CO LTD / HKG';
    for (const template of Object.values(legacy.templates)) template.signatureCompany = '';
    legacy.issuingCarriers[carrierId]!.name = 'AIR GLOBAL LIMITED / HKG';
    (legacy.issuingCarriers[carrierId] as { signatureCompany?: string }).signatureCompany =
      'LEGACY SIGNATURE CO';
    legacy.chargeProfiles['cp_157']!.agent[0] = {
      label: 'MC',
      formula: { kind: 'chargeableWeight', rate: 4.2 },
    };
    (legacy.chargeProfiles['cp_157']!.agent[0]!.formula as { kind: string }).kind = 'perKg';
    for (const destination of Object.values(legacy.destinations)) {
      delete (destination as { haul?: string }).haul;
    }
    delete (legacy as { fuel?: unknown }).fuel;
    // Legacy flat HKD/kg rates and overrides were plain numbers.
    (legacy.rates.iata as unknown as Record<string, unknown>).STN = 66.74;
    (legacy.templates['tpl_157'] as unknown as { rateOverrides: Record<string, unknown> })!
      .rateOverrides = { STN: 70 };
    delete (legacy.rates as { editable?: unknown }).editable;
    (legacy.rates as { locked?: unknown }).locked = { STN: true };

    const migrated = migrateSettings(legacy);

    expect(migrated.rates.iata.STN).toEqual({ n: 66.74 });
    expect(migrated.templates['tpl_157']!.rateOverrides.STN).toEqual({ n: 70 });
    // Every port starts locked again; the draft `locked` map is dropped.
    expect(migrated.rates.editable).toEqual({});
    expect('locked' in migrated.rates).toBe(false);
    expect(migrateSettings(migrated).rates.iata.STN).toEqual({ n: 66.74 });
    expect(migrated.airlines['065']).toBeTruthy();
    expect(migrated.airlines['65']).toBeUndefined();
    expect(migrated.templates['tpl_065']!.prefix).toBe('065');
    expect(migrated.templates['tpl_065']!.label.startsWith('065 ')).toBe(true);
    expect(migrated.issuingCarriers[carrierId]!.name).toBe('AIR GLOBAL LIMITED');
    expect(migrated.issuingCarriers[carrierId]!.city).toBe('HKG');
    expect('signatureCompany' in migrated.issuingCarriers[carrierId]!).toBe(false);
    expect(migrated.templates['tpl_157']!.signatureCompany).toBe('LEGACY SIGNATURE CO');
    expect(migrated.chargeProfiles['cp_157']!.agent[0]!.formula).toEqual({
      kind: 'chargeableWeight',
      rate: 4.2,
    });
    expect(migrated.destinations.STN!.haul).toBe('long');
    expect(migrated.fuel).toEqual([]);
    expect(validateSettings(migrated).errors).toEqual([]);
  });
});

