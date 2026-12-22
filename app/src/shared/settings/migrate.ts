/**
 * Upgrades settings saved by older versions to the current shape:
 * - prefixes padded to 3 digits (65 -> 065)
 * - issuing carrier split into company + city
 * - signature company moved from the carrier to the template
 * - "perKg" formulas become "chargeableWeight"
 * - destinations get a haul, fuel rows exist
 */

import type { ChargeFormula, ChargeLineRule } from '../rules/charges';
import { padPrefix, splitIssuingCarrier } from './seed';
import type { ChargeProfileSettings, Settings } from './types';

interface LegacyCarrier {
  name?: string;
  city?: string;
  signatureCompany?: string;
}

interface LegacyTemplate {
  prefix: string;
  label: string;
  signatureCompany?: string;
  issuingCarrier: string;
  rateOverrides?: Record<string, unknown>;
}

interface LegacySettings
  extends Omit<
    Settings,
    'airlines' | 'issuingCarriers' | 'templates' | 'chargeProfiles' | 'destinations' | 'rates'
  > {
  airlines: Record<string, { prefix?: string }>;
  issuingCarriers: Record<string, LegacyCarrier>;
  templates: Record<string, LegacyTemplate>;
  chargeProfiles: Record<string, ChargeProfileSettings>;
  destinations: Record<string, { haul?: string }>;
  rates?: {
    iata?: Record<string, unknown>;
    locked?: unknown;
    editable?: unknown;
    pending?: unknown;
  };
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/**
 * A single HKD/kg rate (or a template override) becomes a TACT break object:
 * `{ STN: 66.74 }` → `{ STN: { n: 66.74 } }`, i.e. the legacy flat rate is N.
 */
function migrateTactMap(map: Record<string, unknown> | undefined): void {
  if (!map) return;
  for (const [code, value] of Object.entries(map)) {
    if (typeof value === 'number') map[code] = { n: value };
  }
}

function migrateFormula(formula: ChargeFormula): ChargeFormula {
  if ((formula as { kind: string }).kind === 'perKg') {
    const legacy = formula as unknown as { rate: number };
    return { kind: 'chargeableWeight', rate: Number(legacy.rate) || 0 };
  }
  return formula;
}

function migrateLines(lines: (ChargeLineRule | null)[] | undefined): (ChargeLineRule | null)[] {
  if (!Array.isArray(lines)) return [null, null, null];
  const migrated = lines.map((line) =>
    line ? { ...line, formula: migrateFormula(line.formula) } : null,
  );
  while (migrated.length < 3) migrated.push(null);
  return migrated.slice(0, 3);
}

/** Pure, idempotent upgrade of a stored settings object. */
export function migrateSettings(input: unknown): Settings {
  const source = structuredClone(input) as LegacySettings;

  // 1. Move the signature company from the issuing carrier to the templates.
  for (const template of Object.values(source.templates ?? {})) {
    const carrier = source.issuingCarriers?.[template.issuingCarrier];
    if (!template.signatureCompany && carrier?.signatureCompany) {
      template.signatureCompany = carrier.signatureCompany;
    }
  }

  // 2. Split "COMPANY / CITY" and drop the carrier level signature company.
  for (const carrier of Object.values(source.issuingCarriers ?? {})) {
    if (carrier.name && carrier.name.includes(' / ')) {
      const parts = splitIssuingCarrier(carrier.name);
      carrier.name = parts.company;
      carrier.city = parts.city;
    }
    delete carrier.signatureCompany;
  }

  // 3. Pad prefixes to 3 digits (airlines + templates + labels).
  const airlines: Settings['airlines'] = {};
  for (const [key, airline] of Object.entries(source.airlines ?? {})) {
    const prefix = padPrefix(key);
    airlines[prefix] = {
      ...(airline as unknown as Settings['airlines'][string]),
      prefix,
    };
  }
  source.airlines = airlines;
  for (const template of Object.values(source.templates ?? {})) {
    const legacy = template.prefix;
    const prefix = padPrefix(legacy);
    template.prefix = prefix;
    if (legacy !== prefix) {
      if (template.label.startsWith(`${legacy}(`)) {
        template.label = `${prefix}${template.label.slice(legacy.length)}`;
      } else if (template.label.startsWith(`${legacy} `)) {
        template.label = `${prefix}${template.label.slice(legacy.length)}`;
      }
    }
  }

  // 4. Formulas.
  for (const profile of Object.values(source.chargeProfiles ?? {})) {
    profile.agent = migrateLines(profile.agent);
    profile.carrier = migrateLines(profile.carrier);
  }

  // 5. Destinations get a haul (legacy destinations are all long haul from HKG).
  for (const destination of Object.values(source.destinations ?? {})) {
    if (!destination.haul) destination.haul = 'long';
  }

  // 6. Fuel surcharge table. `editable: true` is the only unlock marker; any
  //    other value is dropped so the row comes back as 已鎖.
  if (!Array.isArray(source.fuel)) source.fuel = [];
  for (const row of source.fuel) {
    if (row.editable !== true) delete row.editable;
  }

  // 7. Flat HKD/kg rates become TACT break objects (legacy rate = N).
  if (!isRecord(source.rates)) source.rates = { iata: {} };
  migrateTactMap(source.rates.iata);
  // 8. Rate edit lock: every port starts locked, so only the unlocked ones are stored.
  //    (`locked` was an earlier draft of the same switch and is dropped.)
  const rates = source.rates as { locked?: unknown; editable?: unknown; pending?: unknown };
  delete rates.locked;
  if (!isRecord(rates.editable)) rates.editable = {};
  // 9. TACT PDF imports waiting for a 3-letter code.
  rates.pending = Array.isArray(rates.pending)
    ? rates.pending.filter((row) => isRecord(row) && typeof row.name === 'string')
    : [];
  for (const template of Object.values(source.templates ?? {})) {
    migrateTactMap(template.rateOverrides);
  }

  return source as unknown as Settings;
}
