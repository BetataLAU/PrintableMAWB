/**
 * Pure helpers for destination master data: add / rename / delete a port, and
 * promote a city imported from a TACT rate book into a real destination.
 */

import type { TactCityRow } from '../tact/parse';
import type { DestinationSettings, Settings, TactPendingRow } from './types';

const DEST_CODE = /^[A-Z]{3}$/u;

/** "New York NY" + "US" → "new_york_ny_us" (stable id for the pending list). */
export function pendingId(name: string, country: string): string {
  const slug = name
    .toLowerCase()
    .replace(/[^a-z0-9]+/gu, '_')
    .replace(/^_+|_+$/gu, '');
  return `${slug || 'city'}_${country.toLowerCase() || 'xx'}`;
}

/** Adds a port (empty rates) and leaves it unlocked so the rates can be typed. */
export function addDestination(
  settings: Settings,
  code: string,
  name: string,
  haul: DestinationSettings['haul'] = 'long',
  country = '',
): Settings {
  if (!DEST_CODE.test(code) || settings.destinations[code]) return settings;
  return {
    ...settings,
    destinations: { ...settings.destinations, [code]: { name: name.trim(), haul, country } },
    rates: {
      ...settings.rates,
      editable: { ...settings.rates.editable, [code]: true },
    },
  };
}

/** Renames a port everywhere: destinations, IATA rates, lock map and template overrides. */
export function renameDestination(settings: Settings, from: string, to: string): Settings {
  const destination = settings.destinations[from];
  if (!destination || from === to || !DEST_CODE.test(to) || settings.destinations[to]) {
    return settings;
  }

  const { [from]: _moved, ...destinations } = settings.destinations;
  const iata = { ...settings.rates.iata };
  const rates = iata[from];
  delete iata[from];
  if (rates) iata[to] = rates;

  const editable = { ...settings.rates.editable };
  if (editable[from]) {
    delete editable[from];
    editable[to] = true;
  }

  const templates = Object.fromEntries(
    Object.entries(settings.templates).map(([id, template]) => {
      if (!(from in template.rateOverrides)) return [id, template];
      const overrides = { ...template.rateOverrides };
      const override = overrides[from];
      delete overrides[from];
      if (override) overrides[to] = override;
      return [id, { ...template, rateOverrides: overrides }];
    }),
  );

  return {
    ...settings,
    destinations: { ...destinations, [to]: destination },
    rates: { ...settings.rates, iata, editable },
    templates,
  };
}

export interface DeleteDestinationResult {
  settings: Settings;
  /** Templates that still override this port (deletion is refused when set). */
  blockedBy: string[];
}

/** Deletes a port and its rates; refused while a template still overrides it. */
export function deleteDestination(settings: Settings, code: string): DeleteDestinationResult {
  if (!settings.destinations[code]) return { settings, blockedBy: [] };
  const blockedBy = Object.values(settings.templates)
    .filter((template) => template.rateOverrides[code] !== undefined)
    .map((template) => template.label || template.id);
  if (blockedBy.length > 0) return { settings, blockedBy };

  const { [code]: _removed, ...destinations } = settings.destinations;
  const iata = { ...settings.rates.iata };
  const editable = { ...settings.rates.editable };
  delete iata[code];
  delete editable[code];
  return {
    settings: { ...settings, destinations, rates: { ...settings.rates, iata, editable } },
    blockedBy: [],
  };
}

/** Merges parsed TACT cities into the pending list (duplicates are skipped). */
export function mergePending(
  settings: Settings,
  rows: TactCityRow[],
): { settings: Settings; added: number; skipped: number } {
  const pending: TactPendingRow[] = [...settings.rates.pending];
  const known = new Set(pending.map((row) => row.id));
  let added = 0;
  let skipped = 0;

  for (const row of rows) {
    if (Object.keys(row.rates).length === 0) continue;
    const id = pendingId(row.name, row.country);
    if (known.has(id)) {
      skipped += 1;
      continue;
    }
    known.add(id);
    pending.push({ id, name: row.name, country: row.country, rates: { ...row.rates } });
    added += 1;
  }

  if (added === 0) return { settings, added, skipped };
  return { settings: { ...settings, rates: { ...settings.rates, pending } }, added, skipped };
}

export interface PromotePendingResult {
  settings: Settings;
  error: string | null;
}

/** Turns one pending city into a real destination once the user types its code. */
export function promotePending(
  settings: Settings,
  id: string,
  code: string,
): PromotePendingResult {
  const row = settings.rates.pending.find((item) => item.id === id);
  if (!row) return { settings, error: '找不到這筆匯入資料。' };
  if (!DEST_CODE.test(code)) return { settings, error: '三字碼必須是 3 個大寫英文字母。' };
  if (settings.destinations[code]) return { settings, error: `${code} 已經存在。` };

  return {
    settings: {
      ...settings,
      destinations: {
        ...settings.destinations,
        [code]: { name: row.name.toUpperCase(), haul: 'long', country: row.country },
      },
      rates: {
        ...settings.rates,
        iata: { ...settings.rates.iata, [code]: { ...row.rates } },
        editable: { ...settings.rates.editable, [code]: true },
        pending: settings.rates.pending.filter((item) => item.id !== id),
      },
    },
    error: null,
  };
}
