import { describe, expect, it } from 'vitest';
import { formatSuffix, normalizeMawb, parseMawb } from '../src/shared/mawbNumber';
import { cleanPartyText } from '../src/shared/text';
import { money, roundUp1 } from '../src/shared/format';
import { formatExecutedDate, formatFlightDate, toIsoDate } from '../src/shared/dates';
import { findUnsupportedCharacters, toWinAnsi } from '../src/shared/text';
import { encodingWarnings, findEncodingIssues } from '../src/shared/encoding';

describe('MAWB number', () => {
  it('normalises dashes and spaces', () => {
    expect(normalizeMawb('157-6900 1925')).toBe('15769001925');
  });

  it('validates the mod 7 check digit', () => {
    expect(parseMawb('157-69001925')).toEqual({
      digits: '15769001925',
      prefix: '157',
      suffix: '69001925',
      checkDigitValid: true,
    });
    expect(parseMawb('157-69001926')?.checkDigitValid).toBe(false);
  });

  it('rejects short numbers', () => {
    expect(parseMawb('157-6900192')).toBeNull();
  });

  it('formats the suffix in 4 + 4 groups', () => {
    expect(formatSuffix('69001925')).toBe('6900 1925');
    expect(formatSuffix('700')).toBe('0000 0700');
  });
});

describe('party text cleaning', () => {
  it('keeps the first line break and collapses the rest', () => {
    const input = 'AAAA\nBBBB\nCCCC';
    expect(cleanPartyText(input)).toBe('AAAA\nBBBB CCCC');
  });

  it('removes the space before a comma and collapses double spaces', () => {
    expect(cleanPartyText('ROOM 503 , 5/F')).toBe('ROOM 503, 5/F');
    expect(cleanPartyText('A  B')).toBe('A B');
  });
});

describe('WinAnsi sanitiser', () => {
  it('reports characters Helvetica cannot encode', () => {
    expect(findUnsupportedCharacters('CAINIAO 香港')).toEqual(['香', '港']);
    expect(findUnsupportedCharacters('LINE1\nLINE2')).toEqual([]);
  });

  it('keeps accented latin and silently converts typographic punctuation', () => {
    expect(findUnsupportedCharacters('SOCIÉTÉ “A”')).toEqual([]);
    expect(toWinAnsi('SOCIÉTÉ “A”')).toBe('SOCIÉTÉ "A"');
  });

  it('turns unsupported characters into question marks', () => {
    expect(toWinAnsi('香港')).toBe('??');
  });

  it('converts the full-width colon to ASCII instead of a question mark', () => {
    expect(toWinAnsi('TEL：2977 2900')).toBe('TEL:2977 2900');
    expect(findUnsupportedCharacters('TEL：2977')).toEqual([]);
  });

  it('names the display fields that would print question marks', () => {
    const issues = findEncodingIssues({
      shipper: '香港 CAINIAO',
      consignee: 'CAINIAO',
      handling: 'LINE1\nLINE2',
    });
    expect(issues).toHaveLength(1);
    expect(issues[0]?.field).toBe('shipper');
    expect(issues[0]?.label).toBe('Shipper');
    expect(issues[0]?.characters).toEqual(['香', '港']);
  });

  it('produces readable warnings without duplicates per field', () => {
    const warnings = encodingWarnings({ consignee: '香港 香港' });
    expect(warnings).toHaveLength(1);
    expect(warnings[0]).toContain('Consignee');
    expect(warnings[0]).toContain('香 港');
    expect(encodingWarnings({ consignee: 'CAINIAO' })).toEqual([]);
  });
});

describe('formatting', () => {
  it('rounds up to one decimal like Excel ROUNDUP', () => {
    expect(roundUp1(1710 * 1.48)).toBe(2530.8);
    expect(roundUp1(1.1 * 1.48)).toBe(1.7);
  });

  it('formats HKD amounts', () => {
    expect(money(114125.4)).toBe('HKD 114,125.40');
    expect(money(42)).toBe('HKD 42.00');
  });

  it('formats dates the way the form expects', () => {
    expect(formatFlightDate('2026-10-16')).toBe('16-Oct-2026');
    expect(formatExecutedDate('2026-10-16')).toBe('16 Oct 2026');
    expect(toIsoDate(46311)).toBe('2026-10-16');
  });
});
