import { describe, expect, it } from 'vitest';
import { formatDecimal, sanitizeDecimal } from '../src/shared/decimal';

describe('sanitizeDecimal', () => {
  it('drops leading zeros while typing', () => {
    expect(sanitizeDecimal('04.23')).toBe('4.23');
    expect(sanitizeDecimal('0004.23')).toBe('4.23');
    expect(sanitizeDecimal('00.50')).toBe('0.50');
    expect(sanitizeDecimal('0.5')).toBe('0.5');
    expect(sanitizeDecimal('0')).toBe('0');
    expect(sanitizeDecimal('04.23', 3)).toBe('4.23');
  });

  it('keeps one decimal point and at most two decimals', () => {
    expect(sanitizeDecimal('4.239')).toBe('4.23');
    expect(sanitizeDecimal('4.2.3')).toBe('4.23');
    expect(sanitizeDecimal('4.')).toBe('4.');
    expect(sanitizeDecimal('.5')).toBe('0.5');
    expect(sanitizeDecimal('.')).toBe('0.');
  });

  it('ignores letters, spaces, signs and thousands separators', () => {
    expect(sanitizeDecimal(' 4.23 ')).toBe('4.23');
    expect(sanitizeDecimal('-4.23')).toBe('4.23');
    expect(sanitizeDecimal('4,230')).toBe('4230');
    expect(sanitizeDecimal('abc')).toBe('');
    expect(sanitizeDecimal('')).toBe('');
  });
});

describe('formatDecimal', () => {
  it('renders the stored number without leading zeros', () => {
    expect(formatDecimal(4.23)).toBe('4.23');
    expect(formatDecimal(4)).toBe('4');
    expect(formatDecimal(0.3 + 0.00000000000000004)).toBe('0.3');
    expect(formatDecimal(0)).toBe('0');
  });

  it('handles non-finite values', () => {
    expect(formatDecimal(Number.NaN)).toBe('');
    expect(formatDecimal(Number.POSITIVE_INFINITY)).toBe('');
  });
});
