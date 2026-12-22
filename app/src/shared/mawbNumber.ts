/** MAWB number parsing and formatting (3 digit prefix + 8 digit suffix). */

export interface ParsedMawb {
  digits: string;
  prefix: string;
  suffix: string;
  /** The VBA rule: first 7 digits of the suffix MOD 7 equals the last digit. */
  checkDigitValid: boolean;
}

export function normalizeMawb(raw: string | number | null | undefined): string {
  return String(raw ?? '').replace(/[^0-9]/gu, '');
}

export function parseMawb(raw: string | number | null | undefined): ParsedMawb | null {
  const digits = normalizeMawb(raw);
  if (digits.length !== 11) return null;
  const suffix = digits.slice(3);
  const checkDigitValid = Number(suffix.slice(0, 7)) % 7 === Number(suffix.slice(7));
  return { digits, prefix: digits.slice(0, 3), suffix, checkDigitValid };
}

/** 69001925 -> "6900 1925" (matches the cell number format on the form). */
export function formatSuffix(suffix: string): string {
  const digits = normalizeMawb(suffix).padStart(8, '0');
  return `${digits.slice(0, 4)} ${digits.slice(4)}`;
}

/** 157 + 69001925 -> "157-69001925" (file name and listings use this form). */
export function formatMawb(digits: string): string {
  return `${digits.slice(0, 3)}-${digits.slice(3)}`;
}
