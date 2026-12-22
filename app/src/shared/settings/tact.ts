/**
 * TACT rate breaks: N / 45+ / 100+ / 300+ / 500+ plus the minimum charge.
 *
 * The MAWB prints one Rate class (M / N / Q) and one rate per shipment, so the
 * break is chosen from the chargeable weight: the applicable break, a higher
 * break when "charging as" that weight is cheaper, or the minimum charge.
 */

import { round2 } from '../format';
import type { TactRates } from './types';

/** Rate class printed in the MAWB (M = minimum, N = normal, Q = quantity break). */
export type TactRateClass = 'M' | 'N' | 'Q';

/** Editable fields in the order shown on the settings page. */
export const TACT_FIELDS = [
  { key: 'min', label: 'MIN', unit: '最低收費（金額，非每公斤）' },
  { key: 'n', label: 'N', unit: 'HKD/kg（< 45 kg）' },
  { key: 'kg45', label: '45+', unit: 'HKD/kg（45–99 kg）' },
  { key: 'kg100', label: '100+', unit: 'HKD/kg（100–299 kg，可留空）' },
  { key: 'kg300', label: '300+', unit: 'HKD/kg（300–499 kg，可留空）' },
  { key: 'kg500', label: '500+', unit: 'HKD/kg（500 kg 以上，可留空）' },
] as const;

export type TactFieldKey = (typeof TACT_FIELDS)[number]['key'];

/** Weight breaks (ascending) mapped to their TACT field. */
const WEIGHT_BREAKS: { key: TactFieldKey; minWeight: number }[] = [
  { key: 'n', minWeight: 0 },
  { key: 'kg45', minWeight: 45 },
  { key: 'kg100', minWeight: 100 },
  { key: 'kg300', minWeight: 300 },
  { key: 'kg500', minWeight: 500 },
];

export interface TactSelection {
  /** Rate printed in the Rate column (for M this is the minimum charge amount). */
  rate: number;
  /** Rate class; null = keep the configured default (single flat rate). */
  rateClass: TactRateClass | null;
  /** Weight the freight is based on (as-weight can raise it to the next break). */
  chargeWeight: number;
  /** Freight amount, rounded to cents. */
  freight: number;
  /** True when the minimum charge applies. */
  minimum: boolean;
}

function positive(value: number | undefined): number | null {
  return typeof value === 'number' && Number.isFinite(value) && value > 0 ? value : null;
}

/** Weight breaks that have a rate, ascending. */
export function tactBreaks(
  rates: TactRates | null | undefined,
): { minWeight: number; rate: number }[] {
  if (!rates) return [];
  const breaks: { minWeight: number; rate: number }[] = [];
  for (const field of WEIGHT_BREAKS) {
    const rate = positive(rates[field.key]);
    if (rate !== null) breaks.push({ minWeight: field.minWeight, rate });
  }
  return breaks;
}

/** True when at least one rate (or the minimum charge) is filled in. */
export function hasTactRate(rates: TactRates | null | undefined): boolean {
  if (!rates) return false;
  return positive(rates.min) !== null || tactBreaks(rates).length > 0;
}

/**
 * Picks the rate for one chargeable weight.
 *
 * 1. the break the weight falls in (N below 45 kg, Q above);
 * 2. "as weight": a higher break wins when charging its minimum weight is cheaper;
 * 3. the minimum charge when it is higher than the calculated freight.
 *
 * Only one N rate filled in (the legacy single HKD/kg rate) keeps the old behaviour:
 * no break logic and `rateClass: null` so the configured class prints; MIN can still
 * take over when the freight is lower than the minimum charge.
 */
export function pickTact(
  rates: TactRates | null | undefined,
  weight: number,
): TactSelection | null {
  const breaks = tactBreaks(rates);
  const min = positive(rates?.min);
  const actual = Number.isFinite(weight) && weight > 0 ? weight : 0;

  if (breaks.length === 0) {
    return min === null
      ? null
      : { rate: min, rateClass: 'M', chargeWeight: actual, freight: round2(min), minimum: true };
  }

  // Legacy shape: one N rate and no weight breaks → keep the configured Rate class.
  // The minimum charge can still take over when it is higher.
  if (breaks.length === 1 && breaks[0]!.minWeight === 0) {
    const only = breaks[0]!;
    const freight = round2(actual * only.rate);
    if (min !== null && min > freight) {
      return { rate: min, rateClass: 'M', chargeWeight: actual, freight: round2(min), minimum: true };
    }
    return { rate: only.rate, rateClass: null, chargeWeight: actual, freight, minimum: false };
  }

  const applicable = breaks.filter((item) => item.minWeight <= actual).pop() ?? breaks[0]!;
  // Without an N rate the lowest break is used as the starting weight.
  const charged = applicable.minWeight <= actual ? actual : applicable.minWeight;
  let best: TactSelection = {
    rate: applicable.rate,
    rateClass: applicable.minWeight === 0 ? 'N' : 'Q',
    chargeWeight: charged,
    freight: round2(charged * applicable.rate),
    minimum: false,
  };

  for (const item of breaks) {
    if (item.minWeight <= actual) continue;
    const freight = round2(item.minWeight * item.rate);
    if (freight < best.freight) {
      best = {
        rate: item.rate,
        rateClass: 'Q',
        chargeWeight: item.minWeight,
        freight,
        minimum: false,
      };
    }
  }

  // The minimum charge is a floor on the freight, not a discount.
  if (min !== null && min > best.freight) {
    return { rate: min, rateClass: 'M', chargeWeight: actual, freight: round2(min), minimum: true };
  }
  return best;
}
