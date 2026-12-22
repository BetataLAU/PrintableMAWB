import { describe, expect, it } from 'vitest';
import {
  airlineLabel,
  applyFuelOrder,
  changeFromPrevious,
  filterFuelRows,
  fuelChartGroups,
  fuelRowFor,
  fuelSeries,
  matchesFuelQuery,
  niceRateMax,
  orderFuelRows,
  sortFuelRows,
} from '../src/shared/settings/fuelSeries';
import { seedSettings } from '../src/shared/settings/seed';
import type { FuelRateRow } from '../src/shared/settings/types';

const airlines = seedSettings('2026-10-25T00:00:00.000Z').airlines;

const SEPT: FuelRateRow = {
  id: 'sep',
  airline: '157',
  effectiveFrom: '2026-09-01',
  shortHaul: 1,
  mediumHaul: 2,
  longHaul: 2.5,
};
const OCT: FuelRateRow = {
  id: 'oct',
  airline: '157',
  effectiveFrom: '2026-10-01',
  shortHaul: 1.2,
  mediumHaul: 2.2,
  longHaul: 3,
};
const OTHER: FuelRateRow = {
  id: 'other',
  airline: '233',
  effectiveFrom: '2026-09-15',
  shortHaul: 0.8,
  mediumHaul: 1.5,
  longHaul: 2,
};
const rows = [OCT, OTHER, SEPT];

describe('airlineLabel', () => {
  it('adds the 2-letter code and the airline name', () => {
    expect(airlineLabel('157', airlines)).toBe('157 (QR) QATAR AIRWAYS');
    expect(airlineLabel('999', airlines)).toBe('999');
    expect(airlineLabel('', airlines)).toBe('（未指定航空公司）');
  });
});

describe('matchesFuelQuery', () => {
  it('matches prefix, 2-letter code, name or effective date', () => {
    expect(matchesFuelQuery(OCT, airlines, '157')).toBe(true);
    expect(matchesFuelQuery(OCT, airlines, 'qr')).toBe(true);
    expect(matchesFuelQuery(OCT, airlines, 'qatar')).toBe(true);
    expect(matchesFuelQuery(OCT, airlines, '2026-10')).toBe(true);
    expect(matchesFuelQuery(OTHER, airlines, '157')).toBe(false);
    expect(matchesFuelQuery(OTHER, airlines, '')).toBe(true);
  });

  it('requires every whitespace separated token', () => {
    expect(matchesFuelQuery(OCT, airlines, '157 qatar')).toBe(true);
    expect(matchesFuelQuery(OCT, airlines, '157 5Y')).toBe(false);
  });
});

describe('filterFuelRows', () => {
  it('keeps the table order (airline ascending, newest first)', () => {
    expect(filterFuelRows(rows, airlines, '').map((row) => row.id)).toEqual([
      'oct',
      'sep',
      'other',
    ]);
    expect(filterFuelRows(rows, airlines, '157').map((row) => row.id)).toEqual(['oct', 'sep']);
    expect(filterFuelRows(rows, airlines, 'nope')).toEqual([]);
  });

  it('does not mutate the input array', () => {
    const input = [...rows];
    filterFuelRows(input, airlines, '');
    expect(input).toEqual(rows);
  });
});

describe('fuelChartGroups', () => {
  it('groups the matching rows per airline, oldest first', () => {
    const groups = fuelChartGroups(rows, airlines, '157');
    expect(groups).toHaveLength(1);
    expect(groups[0]?.label).toBe('157 (QR) QATAR AIRWAYS');
    expect(groups[0]?.rows.map((row) => row.id)).toEqual(['sep', 'oct']);
  });

  it('returns one group per airline when the query is broad', () => {
    const groups = fuelChartGroups(rows, airlines, '2026-09');
    expect(groups.map((group) => group.airline)).toEqual(['157', '233']);
  });
});

describe('fuelSeries', () => {
  it('builds ascending arrays and a rounded Y axis', () => {
    const series = fuelSeries([OCT, SEPT]);
    expect(series.dates).toEqual(['2026-09-01', '2026-10-01']);
    expect(series.shortHaul).toEqual([1, 1.2]);
    expect(series.mediumHaul).toEqual([2, 2.2]);
    expect(series.longHaul).toEqual([2.5, 3]);
    expect(series.maxRate).toBe(3);
    expect(series.ticks).toEqual([0, 1.5, 3]);
  });

  it('handles an airline without rows', () => {
    expect(fuelSeries([])).toEqual({
      dates: [],
      shortHaul: [],
      mediumHaul: [],
      longHaul: [],
      maxRate: 1,
      ticks: [0, 0.5, 1],
    });
  });

  it('keeps an all-zero history drawable', () => {
    const zero: FuelRateRow = { ...SEPT, shortHaul: 0, mediumHaul: 0, longHaul: 0 };
    expect(fuelSeries([zero]).maxRate).toBe(1);
  });
});

describe('fuelRowFor', () => {
  it('picks the row in effect on the date', () => {
    expect(fuelRowFor([SEPT, OCT], '157', '2026-10-19')?.id).toBe('oct');
    expect(fuelRowFor([SEPT, OCT], '157', '2026-09-15')?.id).toBe('sep');
    expect(fuelRowFor([SEPT, OCT], '157', '2026-10-01')?.id).toBe('oct');
  });

  it('falls back to the earliest row when every row starts later', () => {
    expect(fuelRowFor([OCT], '157', '2026-01-01')?.id).toBe('oct');
  });

  it('returns null when the airline has no rows', () => {
    expect(fuelRowFor([SEPT], '233', '2026-10-19')).toBeNull();
    expect(fuelRowFor([], '157', '2026-10-19')).toBeNull();
  });
});

describe('changeFromPrevious', () => {
  it('returns the month-over-month percentage change', () => {
    expect(changeFromPrevious([4, 4.23], 1)).toEqual({ previous: 4, percent: 5.8 });
    expect(changeFromPrevious([2.2, 2], 1)).toEqual({ previous: 2.2, percent: -9.1 });
    expect(changeFromPrevious([3, 3], 1)).toEqual({ previous: 3, percent: 0 });
    expect(changeFromPrevious([1, 2, 3], 2)).toEqual({ previous: 2, percent: 50 });
  });

  it('has no percentage for the first record or a zero baseline', () => {
    expect(changeFromPrevious([4, 4.23], 0)).toEqual({ previous: null, percent: null });
    expect(changeFromPrevious([0, 2], 1)).toEqual({ previous: 0, percent: null });
    expect(changeFromPrevious([0, 0], 1)).toEqual({ previous: 0, percent: 0 });
    expect(changeFromPrevious([], 0)).toEqual({ previous: null, percent: null });
    expect(changeFromPrevious([1], 5)).toEqual({ previous: null, percent: null });
  });
});

describe('niceRateMax', () => {
  it('rounds up to a short axis label', () => {
    expect(niceRateMax(0)).toBe(1);
    expect(niceRateMax(3)).toBe(3);
    expect(niceRateMax(3.4)).toBe(4);
    expect(niceRateMax(0.75)).toBe(0.8);
    expect(niceRateMax(12)).toBe(15);
  });
});

describe('sortFuelRows', () => {
  it('sorts oldest first without mutating the input', () => {
    const input = [OCT, SEPT];
    expect(sortFuelRows(input).map((row) => row.id)).toEqual(['sep', 'oct']);
    expect(input.map((row) => row.id)).toEqual(['oct', 'sep']);
  });
});

describe('orderFuelRows', () => {
  it('sorts airline ascending and newest date first without mutating', () => {
    const input = [SEPT, OTHER, OCT];
    expect(orderFuelRows(input).map((row) => row.id)).toEqual(['oct', 'sep', 'other']);
    expect(input.map((row) => row.id)).toEqual(['sep', 'other', 'oct']);
  });
});

describe('applyFuelOrder', () => {
  it('keeps the frozen order even when an edited airline would sort elsewhere', () => {
    const edited = { ...OCT, airline: '999' };
    expect(applyFuelOrder(['sep', 'oct'], [edited, SEPT]).map((row) => row.id)).toEqual([
      'sep',
      'oct',
    ]);
  });

  it('appends rows that are not in the snapshot and skips deleted ones', () => {
    const added = { ...OTHER, id: 'new', airline: '157' };
    expect(applyFuelOrder(['sep', 'gone'], [SEPT, added]).map((row) => row.id)).toEqual([
      'sep',
      'new',
    ]);
  });
});
