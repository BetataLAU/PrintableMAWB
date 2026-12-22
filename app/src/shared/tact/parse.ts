/**
 * Parser for the IATA TACT rate books ("EXPORT FROM HONG KONG TO ...").
 *
 * The books are a 5-column newspaper layout. Every city starts with a
 * carrier-less rate block (the general IATA rate: M / N / 45 / 100 / 300 / 500)
 * followed by one block per airline; the city header only carries the name and
 * the 2-letter country code (no 3-letter airport code).
 */

import type { TactRates } from '../settings/types';

export interface TactTextItem {
  x: number;
  y: number;
  str: string;
}

/** One city with its general (carrier-less) rates. */
export interface TactCityRow {
  name: string;
  country: string;
  rates: TactRates;
}

const PRICE = /^\d+(?:\.\d+)?$/u;
const COUNTRY = /^[A-Z]{2}$/u;
const TYPE = /^(M|N|\d{2,3})$/u;
const BOILERPLATE = /^(Date\/|Min\.|Local|wght|curr|Note)$/u;

/** M / N / 45 / 100 / 300 / 500 → TactRates keys. */
function rateKey(type: string): keyof TactRates | null {
  switch (type) {
    case 'M':
      return 'min';
    case 'N':
      return 'n';
    case '45':
      return 'kg45';
    case '100':
      return 'kg100';
    case '300':
      return 'kg300';
    case '500':
      return 'kg500';
    default:
      return null;
  }
}

interface Row {
  y: number;
  items: TactTextItem[];
}

function groupRows(items: TactTextItem[]): Row[] {
  const rows = new Map<number, TactTextItem[]>();
  for (const item of items) {
    const key = Math.round(item.y / 3) * 3;
    rows.set(key, [...(rows.get(key) ?? []), item]);
  }
  return [...rows.entries()]
    .map(([y, list]) => ({ y, items: list.sort((a, b) => a.x - b.x) }))
    .sort((a, b) => b.y - a.y);
}

function isAllCaps(text: string): boolean {
  return text === text.toUpperCase() && /[A-Z]{3}/u.test(text);
}

/** Cities with the general rates of one PDF, in reading order. */
export function parseTactPages(pages: TactTextItem[][]): TactCityRow[] {
  const cities: TactCityRow[] = [];
  let current: TactCityRow | null = null;

  for (const items of pages) {
    const columnStarts = items
      .filter((item) => item.str.startsWith('Date/'))
      .map((item) => item.x)
      .sort((a, b) => a - b);
    if (columnStarts.length === 0) continue;
    const rightEdge = Math.max(...items.map((item) => item.x)) + 400;
    const bounds = [...columnStarts, rightEdge];

    for (let band = 0; band < columnStarts.length; band += 1) {
      const start = columnStarts[band]!;
      const end = bounds[band + 1]!;
      const bandItems = items.filter((item) => item.x >= start - 2 && item.x < end - 2);

      for (const row of groupRows(bandItems)) {
        const texts = row.items.map((item) => item.str.trim()).filter(Boolean);
        const leftmost = row.items[0]!;
        const isHeader = Math.abs(leftmost.x - start) <= 2;

        // The price is the rightmost number; the type is the number/M/N before it.
        const priceItem = [...row.items].reverse().find((item) => PRICE.test(item.str.trim()));
        const rest = row.items.filter((item) => item !== priceItem);
        const typeItem = [...rest].reverse().find((item) => TYPE.test(item.str.trim()));

        if (isHeader && !priceItem) {
          if (texts.some((text) => BOILERPLATE.test(text))) continue;
          const name = texts
            .filter((text) => !COUNTRY.test(text))
            .join(' ')
            .replace(/\s+/gu, ' ')
            .trim();
          const country = texts.find((text) => COUNTRY.test(text)) ?? '';
          if (!name || isAllCaps(name) || name === 'HONG KONG') continue;
          current = { name, country, rates: {} };
          cities.push(current);
          continue;
        }

        if (!priceItem || !typeItem || !current) continue;
        // Any other text in the row is a carrier name → airline-specific block.
        const hasCarrier = rest.some((item) => item !== typeItem && item.str.trim() !== '');
        if (hasCarrier) continue;
        const key = rateKey(typeItem.str.trim());
        if (!key) continue;
        const value = Number(priceItem.str.trim());
        if (Number.isFinite(value) && value > 0) current.rates[key] ??= value;
      }
    }
  }

  return cities;
}

/** Drops cities without any rate and merges duplicates (same name + country). */
export function mergeTactCities(rows: TactCityRow[]): TactCityRow[] {
  const merged = new Map<string, TactCityRow>();
  for (const row of rows) {
    if (Object.keys(row.rates).length === 0) continue;
    const key = `${row.name.toLowerCase()}|${row.country}`;
    const existing = merged.get(key);
    merged.set(
      key,
      existing ? { ...existing, rates: { ...row.rates, ...existing.rates } } : row,
    );
  }
  return [...merged.values()].sort((a, b) => a.name.localeCompare(b.name));
}
