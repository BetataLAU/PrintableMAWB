/**
 * Editable settings (airlines / issuing carriers / templates / charges / rates).
 *
 * The runtime source of truth is `data/settings.json`; `rules/*.ts` only provide
 * the factory defaults used by `seed.ts`.
 */

import type { ChargeLineRule } from '../rules/charges';

/** How the freight amount is printed. */
export type FreightMode = 'rate' | 'asArranged' | 'asAgreed';
/** How the "other charges" / prepaid totals are printed. */
export type OtherChargesMode = 'amount' | 'asArranged' | 'asAgreed';
/** Which weight is used for the chargeable weight. */
export type ChargeableWeightMode = 'listing' | 'declaredIfHigher' | 'ceilHalfKg';
/** Which date is printed in "Executed on". */
export type ExecutedDateMode = 'flightDate' | 'today';

export interface AirlineSettings {
  /** 3-digit MAWB prefix, e.g. "157". */
  prefix: string;
  /** 2-letter airline designator (QR, 5Y, KZ…), maintained by hand. */
  code: string;
  name: string;
  address: string;
  /** Template used when a LOT has no explicit choice. */
  defaultTemplate: string;
  enabled: boolean;
}

export interface IssuingCarrierSettings {
  /** Company name; the MAWB prints "{name} / {city}". */
  name: string;
  city: string;
  raCode: string;
  signatureName: string;
}

export interface ChargeProfileSettings {
  label: string;
  /** Left column (Q47..U49), up to three rows. */
  agent: (ChargeLineRule | null)[];
  /** Right column (AB47..AF49), up to three rows. */
  carrier: (ChargeLineRule | null)[];
  /** Statement printed in P51. */
  statement?: string;
  /** Extra wording printed in A40 (933 only). */
  remarkText?: string;
}

export interface TemplateSettings {
  id: string;
  /** Full label, e.g. "157(QR) + AIR GLOBAL LIMITED / HKG". */
  label: string;
  /** Compact label for lists, e.g. "157(QR)·AGL". */
  shortName: string;
  /** Extra search keyword(s). */
  alias: string;
  prefix: string;
  /** Key of `Settings.issuingCarriers`. */
  issuingCarrier: string;
  iataCode: string;
  /** Optional; empty means "do not print". */
  accountNo: string;
  /** Empty = inherit from the issuing carrier. */
  raCode: string;
  signatureName: string;
  signatureCompany: string;
  /** Key of `Settings.chargeProfiles`. */
  chargeProfile: string;
  /** Destination overrides; empty = use the IATA rate. */
  rateOverrides: Record<string, TactRates>;
  freightMode: FreightMode;
  otherChargesMode: OtherChargesMode;
  chargeableWeight: ChargeableWeightMode;
  executedDate: ExecutedDateMode;
  tcRate: { normal: number; bulk: number };
  /** Empty = inherit from `defaults`. */
  prepaidStatement: string;
  /** Empty = inherit from `defaults`. */
  currency: string;
  base: string;
  enabled: boolean;
  revision: number;
  updatedAt: string;
}

export interface DestinationSettings {
  name: string;
  /** Which fuel-surcharge column applies to this destination. */
  haul: Haul;
  /** 2-letter ISO country code (TACT import); optional. */
  country?: string;
}

/**
 * TACT breaks for one destination. Units are HKD/kg except `min`, which is the
 * minimum charge amount. `n` alone = the legacy single flat rate; 100+ / 300+ /
 * 500+ are optional and left empty when TACT has no such break.
 */
export interface TactRates {
  min?: number;
  n?: number;
  kg45?: number;
  kg100?: number;
  kg300?: number;
  kg500?: number;
}

/** A city imported from a TACT rate book; its 3-letter code is filled in later. */
export interface TactPendingRow {
  /** Stable slug built from the city name + country. */
  id: string;
  name: string;
  country: string;
  rates: TactRates;
}

/** TACT rate settings: the IATA defaults plus the per-port edit lock. */
export interface RatesSettings {
  iata: Record<string, TactRates>;
  /**
   * Ports the user unlocked for editing (`true` = 可修改).
   * A port without an entry is **locked by default** (已鎖).
   */
  editable: Record<string, boolean>;
  /** Cities imported from TACT PDFs, waiting for their 3-letter code. */
  pending: TactPendingRow[];
}

export type Haul = 'short' | 'medium' | 'long';

/** One fuel-surcharge row per airline + effective date. */
export interface FuelRateRow {
  id: string;
  /** 3-digit airline prefix. */
  airline: string;
  /** ISO date (yyyy-mm-dd); the latest row on or before the flight date wins. */
  effectiveFrom: string;
  shortHaul: number;
  mediumHaul: number;
  longHaul: number;
  /**
   * `true` = 可修改；omitted = 已鎖.
   * Saving strips the flag (`lockRowsForSave`), so stored rows are always locked.
   */
  editable?: boolean;
}

export interface SettingsDefaults {
  currency: string;
  origin: string;
  originCity: string;
  executedPlace: string;
  rateClass: string;
  nvd: string;
  declaredValue: string;
  insurance: string;
  prepaidStatement: string;
  /** `{dest}` is replaced with the destination code. */
  tsStatement: string;
}

export interface Settings {
  version: number;
  updatedAt: string;
  airlines: Record<string, AirlineSettings>;
  issuingCarriers: Record<string, IssuingCarrierSettings>;
  templates: Record<string, TemplateSettings>;
  chargeProfiles: Record<string, ChargeProfileSettings>;
  destinations: Record<string, DestinationSettings>;
  rates: RatesSettings;
  /** Fuel surcharge rows (airline + effective date + 3 haul rates). */
  fuel: FuelRateRow[];
  defaults: SettingsDefaults;
}

/** Everything `buildMawb` needs for one row (template + destination resolved). */
export interface MawbRules {
  templateId: string;
  prefix: string;
  /** Airline name and address, joined with a newline for box Z3. */
  airlineName: string;
  issuingCarrier: string;
  iataCode: string;
  iataAccount: string;
  raCode: string;
  signatureName: string;
  signatureCompany: string;
  destinationName: string;
  /** TACT breaks for the destination (empty object = no rate configured). */
  tact: TactRates;
  /** Fuel surcharge for this row's flight date / destination haul. */
  fuelRate: number | null;
  freightMode: FreightMode;
  otherChargesMode: OtherChargesMode;
  chargeableWeight: ChargeableWeightMode;
  executedDate: ExecutedDateMode;
  tcRate: { normal: number; bulk: number };
  charge: ChargeProfileSettings;
  prepaidStatement: string;
  tsStatement: string;
  currency: string;
  origin: string;
  originCity: string;
  /** Printed when the destination only has a single flat rate (no break logic). */
  rateClass: string;
  nvd: string;
  declaredValue: string;
  insurance: string;
  executedPlace: string;
}
