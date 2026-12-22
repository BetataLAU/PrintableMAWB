/**
 * Text-entry helpers for decimal rate inputs (HKD/kg, max 2 decimals).
 *
 * A controlled `<input type="number">` cannot remove a typed leading zero when
 * the numeric value stays the same (`04.23` → `4.23`), so the rate inputs keep
 * the raw text in local state and normalise it through these helpers.
 */

/** Digits and at most one dot; leading zeros are dropped and decimals truncated. */
export function sanitizeDecimal(raw: string, decimals = 2): string {
  const cleaned = raw.replace(/[^\d.]/gu, '');
  const [whole = '', ...rest] = cleaned.split('.');
  const fraction = rest.join('').slice(0, Math.max(0, decimals));
  const integer = whole.replace(/^0+(?=\d)/u, '');
  if (rest.length === 0) return integer;
  // A bare "." becomes "0." so typing ".5" reads as 0.5.
  return `${integer || '0'}.${fraction}`;
}

/** Canonical display text: 4.23 → "4.23", 4 → "4", NaN → "". */
export function formatDecimal(value: number, decimals = 2): string {
  if (!Number.isFinite(value)) return '';
  const factor = 10 ** Math.max(0, decimals);
  return String(Math.round(value * factor) / factor);
}
