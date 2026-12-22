/**
 * Resolves the effective rules for one MAWB row.
 *
 * Priority: template → issuing carrier / airline master → global defaults.
 */

import { issuingCarrierLabel, seedSettings } from './seed';
import { hasTactRate } from './tact';
import type { FuelRateRow, Haul, MawbRules, Settings, TemplateSettings } from './types';

let seeded: Settings | null = null;

/** Built-in settings (factory defaults); used when no settings were loaded. */
export function defaultSettings(): Settings {
  seeded ??= seedSettings();
  return seeded;
}

/** The template a prefix should use when the LOT/MAWB did not choose one. */
export function templateFor(
  settings: Settings,
  prefix: string,
  templateId?: string | null,
): TemplateSettings | null {
  if (templateId) {
    const explicit = settings.templates[templateId];
    if (explicit) return explicit;
  }
  const airline = settings.airlines[prefix];
  const preferred = airline?.defaultTemplate ? settings.templates[airline.defaultTemplate] : null;
  if (preferred) return preferred;
  return (
    Object.values(settings.templates).find((item) => item.prefix === prefix && item.enabled) ?? null
  );
}

function rateForHaul(row: FuelRateRow, haul: Haul): number {
  if (haul === 'short') return row.shortHaul;
  if (haul === 'medium') return row.mediumHaul;
  return row.longHaul;
}

/**
 * Fuel rate for a flight: the latest row whose effective date is on or before
 * the flight date; falls back to the earliest row when the table starts later.
 */
export function fuelRateFor(
  settings: Settings,
  prefix: string,
  flightDate: string,
  haul: Haul,
): number | null {
  const rows = settings.fuel
    .filter((row) => row.airline === prefix)
    .slice()
    .sort((a, b) => a.effectiveFrom.localeCompare(b.effectiveFrom));
  if (rows.length === 0) return null;
  const applicable = rows.filter((row) => row.effectiveFrom <= flightDate);
  const chosen = applicable.length > 0 ? applicable[applicable.length - 1]! : rows[0]!;
  const rate = rateForHaul(chosen, haul);
  return Number.isFinite(rate) ? rate : null;
}

/** Flat rule set for `buildMawb` (destination + flight date resolved too). */
export function resolveRules(
  settings: Settings,
  templateId: string,
  destination: string,
  flightDate = '',
): MawbRules | null {
  const template = settings.templates[templateId];
  if (!template) return null;
  const airline = settings.airlines[template.prefix];
  const carrier = settings.issuingCarriers[template.issuingCarrier];
  const profile = settings.chargeProfiles[template.chargeProfile] ?? {
    label: '',
    agent: [],
    carrier: [],
  };
  const name = airline?.name ?? '';
  const address = airline?.address ?? '';
  /** Template override wins, then the IATA default; empty object = no rate. */
  const tact =
    [template.rateOverrides[destination], settings.rates.iata[destination]].find((rates) =>
      hasTactRate(rates),
    ) ?? {};
  const destinationSettings = settings.destinations[destination];

  return {
    templateId: template.id,
    prefix: template.prefix,
    airlineName: address ? `${name}\n${address}` : name,
    issuingCarrier: carrier
      ? issuingCarrierLabel(carrier.name, carrier.city)
      : template.issuingCarrier,
    iataCode: template.iataCode,
    iataAccount: template.accountNo,
    raCode: template.raCode || carrier?.raCode || '',
    signatureName: template.signatureName || carrier?.signatureName || '',
    signatureCompany: template.signatureCompany,
    destinationName: destinationSettings?.name ?? '',
    tact,
    fuelRate: fuelRateFor(
      settings,
      template.prefix,
      flightDate,
      destinationSettings?.haul ?? 'long',
    ),
    freightMode: template.freightMode,
    otherChargesMode: template.otherChargesMode,
    chargeableWeight: template.chargeableWeight,
    executedDate: template.executedDate,
    tcRate: template.tcRate,
    charge: profile,
    prepaidStatement: template.prepaidStatement || settings.defaults.prepaidStatement,
    tsStatement: settings.defaults.tsStatement,
    currency: template.currency || settings.defaults.currency,
    origin: settings.defaults.origin,
    originCity: settings.defaults.originCity,
    rateClass: settings.defaults.rateClass,
    nvd: settings.defaults.nvd,
    declaredValue: settings.defaults.declaredValue,
    insurance: settings.defaults.insurance,
    executedPlace: settings.defaults.executedPlace,
  };
}

/** Rules from the factory defaults (callers that do not load settings yet). */
export function defaultRulesFor(
  prefix: string,
  destination: string,
  flightDate = '',
): MawbRules | null {
  const settings = defaultSettings();
  const template = templateFor(settings, prefix);
  return template ? resolveRules(settings, template.id, destination, flightDate) : null;
}
