import { describe, expect, it } from 'vitest';
import { matchesLotQuery, splitHighlight } from '../src/shared/search';

const lot = {
  label: 'QR8415/19-OCT',
  flightNo: 'QR8415',
  flightDate: '2026-10-19',
  destinations: ['STN', 'FRA'],
};

describe('matchesLotQuery', () => {
  it('matches partial label, flight number, date and destination', () => {
    expect(matchesLotQuery(lot, 'qr8415')).toBe(true);
    expect(matchesLotQuery(lot, '19-oct')).toBe(true);
    expect(matchesLotQuery(lot, '2026-10')).toBe(true);
    expect(matchesLotQuery(lot, 'fra')).toBe(true);
  });

  it('returns every LOT for an empty query', () => {
    expect(matchesLotQuery(lot, '   ')).toBe(true);
  });

  it('rejects unrelated text', () => {
    expect(matchesLotQuery(lot, 'ZZZ')).toBe(false);
  });
});

describe('splitHighlight', () => {
  it('marks the hit and keeps the original casing', () => {
    expect(splitHighlight('QR8415/19-OCT', 'qr8415')).toEqual([
      { text: 'QR8415', match: true },
      { text: '/19-OCT', match: false },
    ]);
  });

  it('marks every occurrence', () => {
    expect(splitHighlight('STN/STN', 'stn')).toEqual([
      { text: 'STN', match: true },
      { text: '/', match: false },
      { text: 'STN', match: true },
    ]);
  });

  it('returns the whole text when there is no hit or the query is empty', () => {
    expect(splitHighlight('QR8415', 'ZZZ')).toEqual([{ text: 'QR8415', match: false }]);
    expect(splitHighlight('QR8415', '   ')).toEqual([{ text: 'QR8415', match: false }]);
  });
});
