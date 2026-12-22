/**
 * Factory defaults derived from the legacy rule tables.
 *
 * Used when `data/settings.json` does not exist yet (and by the tests), so the
 * app keeps working exactly as before the settings page existed.
 */

import { CARRIERS, SIGNATURES } from '../rules/carriers';
import { CHARGE_RULES, type ChargeRule } from '../rules/charges';
import { DESTINATIONS } from '../rules/destinations';
import type {
  AirlineSettings,
  ChargeProfileSettings,
  DestinationSettings,
  IssuingCarrierSettings,
  Settings,
  TactRates,
  TemplateSettings,
} from './types';

/** Box A40 "prepaid" statement printed for every airline except 488. */
export const PREPAID_STATEMENT = [
  '*FREIGHT PREPAID*',
  '**C/O AIR GLOBAL LIMITED.',
  'ROOM 503, 5/F, HARBOUR CENTRE, TOWER 2, 8 HOK',
  'CHEUNG STREET, HUNGHOM, KOWLOON, HONG KONG.',
].join('\n');

/** Prefixes whose freight amount is printed as "AS ARRANGED". */
const AS_ARRANGED = new Set(['233', '485', '488']);
/** Prefixes whose other-charges / prepaid totals are printed as "AS ARRANGED". */
const ARRANGED_TOTALS = new Set(['233', '488']);

/**
 * Well-known IATA airline designators (labels/search only, never printed).
 * Unknown airlines stay empty so the user can fill them in the settings page.
 */
const AIRLINE_CODES: Record<string, string> = {
  '65': 'SV',
  '71': 'ET',
  '157': 'QR',
  '172': 'CV',
  '180': 'KE',
  '233': '5Y',
  '317': 'CC',
  '369': '5Y',
  '406': '5X',
  '485': '8V',
  '501': '7L',
  '574': 'CC',
  '756': '3V',
  '828': 'RH',
  '933': 'KZ',
};

/** "QATAR AIRWAYS" / "ONE AIR LTD\nBECKETTS PLACE…" -> name + address. */
export function splitCarrierName(value: string): { name: string; address: string } {
  const lines = String(value ?? '').split('\n');
  return {
    name: (lines[0] ?? '').trim(),
    address: lines.slice(1).join('\n').trim(),
  };
}

/** MAWB prefixes are always 3 digits: 65 -> 065. */
export function padPrefix(prefix: string): string {
  return String(prefix ?? '').trim().padStart(3, '0');
}

/** "AIR GLOBAL LIMITED / HKG" -> { company: "AIR GLOBAL LIMITED", city: "HKG" }. */
export function splitIssuingCarrier(value: string): { company: string; city: string } {
  const source = String(value ?? '').trim();
  const index = source.lastIndexOf(' / ');
  if (index < 0) return { company: source, city: 'HKG' };
  return {
    company: source.slice(0, index).trim(),
    city: source.slice(index + 3).trim() || 'HKG',
  };
}

/** "{company} / {city}" as printed in the MAWB Issuing Carrier box. */
export function issuingCarrierLabel(name: string, city: string): string {
  return [name.trim(), city.trim()].filter(Boolean).join(' / ');
}

/** "AIR GLOBAL LIMITED / HKG" -> "ic_air_global_limited_hkg". */
export function carrierKey(name: string): string {
  const slug = String(name ?? '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/gu, '_')
    .replace(/^_+|_+$/gu, '');
  return `ic_${slug || 'carrier'}`;
}

function chargeProfileFor(
  prefix: string,
  rule: ChargeRule | undefined,
  profiles: Record<string, ChargeProfileSettings>,
  seen: Map<string, string>,
): string {
  const source = rule ?? { agent: [], carrier: [] };
  const signature = JSON.stringify(source);
  const existing = seen.get(signature);
  if (existing) return existing;
  const id = `cp_${prefix}`;
  profiles[id] = { label: `${prefix} 費用`, ...source };
  seen.set(signature, id);
  return id;
}

/** Builds the editable settings from the legacy `rules/*.ts` tables. */
export function seedSettings(now = new Date().toISOString()): Settings {
  const airlines: Record<string, AirlineSettings> = {};
  const issuingCarriers: Record<string, IssuingCarrierSettings> = {};
  const templates: Record<string, TemplateSettings> = {};
  const chargeProfiles: Record<string, ChargeProfileSettings> = {};
  const seenProfiles = new Map<string, string>();

  for (const [legacyPrefix, carrier] of Object.entries(CARRIERS)) {
    const prefix = padPrefix(legacyPrefix);
    const { name, address } = splitCarrierName(carrier.carrierName);
    const code = AIRLINE_CODES[legacyPrefix] ?? '';
    const carrierId = carrierKey(carrier.issuingCarrier);
    const signature = SIGNATURES[carrier.issuingCarrier];
    const issuing = splitIssuingCarrier(carrier.issuingCarrier);

    if (!issuingCarriers[carrierId]) {
      issuingCarriers[carrierId] = {
        name: issuing.company,
        city: issuing.city,
        raCode: signature?.raCode ?? '',
        signatureName: signature?.signatureName ?? 'SPX',
      };
    }

    const templateId = `tpl_${prefix}`;
    airlines[prefix] = {
      prefix,
      code,
      name,
      address,
      defaultTemplate: templateId,
      enabled: true,
    };
    templates[templateId] = {
      id: templateId,
      label: `${prefix}${code ? `(${code})` : ''} + ${issuingCarrierLabel(issuing.company, issuing.city)}`,
      shortName: '',
      alias: '',
      prefix,
      issuingCarrier: carrierId,
      iataCode: carrier.iataCode,
      accountNo: carrier.iataAccount,
      raCode: '',
      signatureName: '',
      signatureCompany: prefix === '488' ? 'AIR GLOBAL LIMITED' : (signature?.signatureCompany ?? ''),
      chargeProfile: chargeProfileFor(prefix, CHARGE_RULES[prefix], chargeProfiles, seenProfiles),
      rateOverrides: {},
      freightMode: AS_ARRANGED.has(prefix) ? 'asArranged' : 'rate',
      otherChargesMode: ARRANGED_TOTALS.has(prefix) ? 'asArranged' : 'amount',
      chargeableWeight:
        prefix === '233' ? 'declaredIfHigher' : prefix === '157' ? 'ceilHalfKg' : 'listing',
      executedDate: prefix === '157' ? 'flightDate' : 'today',
      tcRate: legacyPrefix === '71' ? { normal: 1.5, bulk: 1.7 } : { normal: 1.48, bulk: 1.68 },
      prepaidStatement: prefix === '488' ? '*FREIGHT PREPAID*' : '',
      currency: '',
      base: 'CNEE_ORANGE',
      enabled: true,
      revision: 1,
      updatedAt: now,
    };
  }

  const destinations: Record<string, DestinationSettings> = {};
  const iata: Record<string, TactRates> = {};
  for (const [code, rule] of Object.entries(DESTINATIONS)) {
    destinations[code] = { name: rule.name, haul: 'long' };
    // The legacy table only had one HKD/kg rate; keep it as the N (flat) rate.
    if (rule.rate !== null) iata[code] = { n: rule.rate };
  }

  return {
    version: 1,
    updatedAt: now,
    airlines,
    issuingCarriers,
    templates,
    chargeProfiles,
    destinations,
    rates: { iata, editable: {}, pending: [] },
    fuel: [],
    defaults: {
      currency: 'HKD',
      origin: 'HKG',
      originCity: 'HONG KONG',
      executedPlace: 'HONG KONG',
      rateClass: 'Q',
      nvd: 'N.V.D.',
      declaredValue: 'AS PER INV.',
      insurance: 'NIL',
      prepaidStatement: PREPAID_STATEMENT,
      tsStatement: 'T/S CARGO FM CHINA TO {dest} VIA HKG BY TRUCK.',
    },
  };
}
