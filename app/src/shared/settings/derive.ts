/**
 * "從現有 LOT 反推": finds the airline / issuing carrier combinations already
 * present in the LOT data and proposes the missing templates and destinations.
 */

import { CARRIERS } from '../rules/carriers';
import { DESTINATIONS } from '../rules/destinations';
import { seedSettings, splitCarrierName } from './seed';
import type { Settings } from './types';

export interface LotLike {
  id: string;
  rows: { mawb: string; destination: string }[];
  profiles?: Record<string, string>;
}

export type DeriveAction = 'exists' | 'create' | 'unresolved';

export interface DeriveTemplateRow {
  prefix: string;
  airlineName: string;
  airlineCode: string;
  issuingCarrierName: string;
  templateId: string | null;
  action: DeriveAction;
  lotIds: string[];
}

export interface DeriveDestinationRow {
  code: string;
  name: string;
  action: DeriveAction;
  lotIds: string[];
}

export interface DeriveResult {
  templates: DeriveTemplateRow[];
  destinations: DeriveDestinationRow[];
  /** Airlines that still miss their 2-letter designator. */
  missingAirlineCodes: string[];
}

function addTo(map: Map<string, Set<string>>, key: string, lotId: string): void {
  const set = map.get(key) ?? new Set<string>();
  set.add(lotId);
  map.set(key, set);
}

/** Reads the LOT rows and reports what the settings are still missing. */
export function deriveFromLots(lots: LotLike[], settings: Settings): DeriveResult {
  const prefixLots = new Map<string, Set<string>>();
  const destLots = new Map<string, Set<string>>();
  const chosenTemplate = new Map<string, string>();

  for (const lot of lots) {
    for (const row of lot.rows) {
      const prefix = row.mawb.slice(0, 3);
      addTo(prefixLots, prefix, lot.id);
      addTo(destLots, row.destination.trim().toUpperCase(), lot.id);
      const chosen = lot.profiles?.[prefix];
      if (chosen && !chosenTemplate.has(prefix)) chosenTemplate.set(prefix, chosen);
    }
  }

  const templates: DeriveTemplateRow[] = [...prefixLots.entries()]
    .map(([prefix, lotIds]) => {
      const airline = settings.airlines[prefix];
      const legacy = CARRIERS[prefix] ?? CARRIERS[String(Number(prefix))];
      const existing =
        settings.templates[chosenTemplate.get(prefix) ?? ''] ??
        settings.templates[airline?.defaultTemplate ?? ''];
      return {
        prefix,
        airlineName: airline?.name ?? splitCarrierName(legacy?.carrierName ?? '').name,
        airlineCode: airline?.code ?? '',
        issuingCarrierName: existing
          ? (settings.issuingCarriers[existing.issuingCarrier]?.name ?? '')
          : (legacy?.issuingCarrier ?? ''),
        templateId: existing?.id ?? null,
        action: existing ? 'exists' : legacy ? 'create' : 'unresolved',
        lotIds: [...lotIds].sort(),
      } satisfies DeriveTemplateRow;
    })
    .sort((a, b) => a.prefix.localeCompare(b.prefix));

  const destinations: DeriveDestinationRow[] = [...destLots.entries()]
    .map(([code, lotIds]) => {
      const existing = settings.destinations[code];
      const legacy = DESTINATIONS[code];
      return {
        code,
        name: existing?.name ?? legacy?.name ?? '',
        action: existing ? 'exists' : legacy ? 'create' : 'unresolved',
        lotIds: [...lotIds].sort(),
      } satisfies DeriveDestinationRow;
    })
    .sort((a, b) => a.code.localeCompare(b.code));

  return {
    templates,
    destinations,
    missingAirlineCodes: [...prefixLots.keys()]
      .filter((prefix) => !settings.airlines[prefix]?.code)
      .sort(),
  };
}

export interface DeriveApplyResult {
  settings: Settings;
  created: {
    airlines: string[];
    carriers: string[];
    templates: string[];
    profiles: string[];
    destinations: string[];
  };
}

/**
 * Copies the missing entries from the factory seed. Existing entries are never
 * overwritten, so this can be run repeatedly.
 */
export function applyDerive(settings: Settings, result: DeriveResult): DeriveApplyResult {
  const next = structuredClone(settings);
  const seed = seedSettings(settings.updatedAt);
  const created: DeriveApplyResult['created'] = {
    airlines: [],
    carriers: [],
    templates: [],
    profiles: [],
    destinations: [],
  };

  for (const row of result.templates) {
    if (row.action !== 'create') continue;
    const seedAirline = seed.airlines[row.prefix];
    const seedTemplate = seedAirline ? seed.templates[seedAirline.defaultTemplate] : undefined;
    if (!seedAirline || !seedTemplate) continue;

    if (!next.airlines[row.prefix]) {
      next.airlines[row.prefix] = structuredClone(seedAirline);
      created.airlines.push(row.prefix);
    }
    const carrierId = seedTemplate.issuingCarrier;
    if (!next.issuingCarriers[carrierId] && seed.issuingCarriers[carrierId]) {
      next.issuingCarriers[carrierId] = structuredClone(seed.issuingCarriers[carrierId]);
      created.carriers.push(carrierId);
    }
    if (!next.chargeProfiles[seedTemplate.chargeProfile]) {
      const profile = seed.chargeProfiles[seedTemplate.chargeProfile];
      if (profile) {
        next.chargeProfiles[seedTemplate.chargeProfile] = structuredClone(profile);
        created.profiles.push(seedTemplate.chargeProfile);
      }
    }
    if (!next.templates[seedTemplate.id]) {
      next.templates[seedTemplate.id] = structuredClone(seedTemplate);
      created.templates.push(seedTemplate.id);
    }
    if (!next.airlines[row.prefix]!.defaultTemplate) {
      next.airlines[row.prefix]!.defaultTemplate = seedTemplate.id;
    }
  }

  for (const row of result.destinations) {
    if (row.action !== 'create') continue;
    const seedDestination = seed.destinations[row.code];
    if (!seedDestination) continue;
    next.destinations[row.code] = structuredClone(seedDestination);
    const rate = seed.rates.iata[row.code];
    if (rate !== undefined && next.rates.iata[row.code] === undefined) {
      next.rates.iata[row.code] = rate;
    }
    created.destinations.push(row.code);
  }

  return { settings: next, created };
}
