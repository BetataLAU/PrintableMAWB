import { describe, expect, it } from 'vitest';
import { findColumnForField, normalizeHeader } from '../src/shared/headers';

describe('normalizeHeader', () => {
  it('removes spaces, punctuation and case like the importer', () => {
    expect(normalizeHeader(' MAWB # ')).toBe('mawb#');
    expect(normalizeHeader("Shipper's Name and Address")).toBe('shippersnameandaddress');
    expect(normalizeHeader('（件數）')).toBe('件數');
    expect(normalizeHeader(null)).toBe('');
  });
});

describe('findColumnForField', () => {
  const columns = [
    { index: 0, text: '總提運單號' },
    { index: 1, text: '目的站' },
    { index: 2, text: '航班日期' },
    { index: 3, text: '件數' },
    { index: 4, text: 'MAWB NO.' },
    { index: 5, text: '   ' },
  ];

  it('matches a Chinese alias', () => {
    expect(findColumnForField('destination', columns)).toBe(1);
    expect(findColumnForField('pieces', columns)).toBe(3);
  });

  it('matches an English alias regardless of spacing and case', () => {
    expect(findColumnForField('mawb', columns)).toBe(0);
    expect(findColumnForField('flightDate', columns)).toBe(2);
  });

  it('skips a column another field already uses, preferring a free match', () => {
    const duplicates = [
      { index: 0, text: '日期' },
      { index: 1, text: 'Date' },
    ];
    expect(findColumnForField('flightDate', duplicates)).toBe(0);
    expect(findColumnForField('flightDate', duplicates, { flightDate: 0 })).toBe(1);
  });

  it('returns null when nothing matches, so the user drags it manually', () => {
    expect(findColumnForField('shipper', columns)).toBeNull();
    expect(findColumnForField('shipper', [])).toBeNull();
  });
});
