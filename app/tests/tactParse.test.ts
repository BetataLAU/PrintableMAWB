import { describe, expect, it } from 'vitest';
import {
  mergeTactCities,
  parseTactPages,
  type TactTextItem,
} from '../src/shared/tact/parse';

/** Builds one column of the TACT table: header row + city blocks. */
function item(x: number, y: number, str: string): TactTextItem {
  return { x, y, str };
}

const HEADER = [
  item(10, 200, 'Date/'),
  item(47, 200, 'Type'),
  item(83, 200, 'wght'),
  item(100, 200, 'curr'),
];

describe('parseTactPages', () => {
  it('reads the carrier-less general rates of each city', () => {
    const page = [
      ...HEADER,
      item(10, 190, 'EXPORT FROM HONG KONG TO WORLDWIDE'),
      item(10, 170, 'London'),
      item(68, 170, 'GB'),
      item(83, 165, 'M'),
      item(100, 165, '448.00'),
      item(83, 160, 'N'),
      item(100, 160, '88.97'),
      item(83, 155, '45'),
      item(100, 155, '66.74'),
      // Carrier block: skipped.
      item(47, 150, 'MH'),
      item(83, 150, 'M'),
      item(100, 150, '468.00'),
      item(10, 140, 'Madrid'),
      item(68, 140, 'ES'),
      item(83, 135, 'M'),
      item(100, 135, '392.00'),
      item(83, 130, '500'),
      item(100, 130, '36.00'),
    ];

    expect(parseTactPages([page])).toEqual([
      { name: 'London', country: 'GB', rates: { min: 448, n: 88.97, kg45: 66.74 } },
      { name: 'Madrid', country: 'ES', rates: { min: 392, kg500: 36 } },
    ]);
  });

  it('keeps filling the last city when a block continues on the next page', () => {
    const page1 = [
      ...HEADER,
      item(10, 170, 'London'),
      item(68, 170, 'GB'),
      item(83, 165, 'N'),
      item(100, 165, '88.97'),
    ];
    const page2 = [
      ...HEADER,
      item(83, 195, '100'),
      item(100, 195, '50.00'),
    ];
    expect(parseTactPages([page1, page2])).toEqual([
      { name: 'London', country: 'GB', rates: { n: 88.97, kg100: 50 } },
    ]);
  });

  it('ignores the page boilerplate headers', () => {
    const page = [
      ...HEADER,
      item(10, 190, 'HONG KONG TO'),
      item(10, 185, 'HONG KONG'),
      item(68, 185, 'HK'),
      item(10, 180, 'HONG KONG $'),
      item(68, 180, 'HKD'),
    ];
    expect(parseTactPages([page])).toEqual([]);
  });
});

describe('mergeTactCities', () => {
  it('dedupes by name + country and prefers the first values', () => {
    const merged = mergeTactCities([
      { name: 'London', country: 'GB', rates: { n: 90 } },
      { name: 'london', country: 'GB', rates: { n: 99, kg45: 70 } },
      { name: 'Empty', country: 'US', rates: {} },
    ]);
    expect(merged).toEqual([{ name: 'London', country: 'GB', rates: { n: 90, kg45: 70 } }]);
  });
});
