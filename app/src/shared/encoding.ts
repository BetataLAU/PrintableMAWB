import { FIELD_LABELS } from './fieldLabels';
import { findUnsupportedCharacters } from './text';
import type { MawbDisplay } from './types';

export interface EncodingIssue {
  field: keyof MawbDisplay;
  label: string;
  characters: string[];
}

/**
 * Lists display fields containing characters the built-in Helvetica font cannot
 * encode. Those characters are printed as "?" by the renderer, so the user has
 * to be warned before the PDF goes out.
 */
export function findEncodingIssues(display: Partial<MawbDisplay>): EncodingIssue[] {
  const issues: EncodingIssue[] = [];
  for (const [field, label] of Object.entries(FIELD_LABELS) as [keyof MawbDisplay, string][]) {
    const value = display[field];
    if (!value) continue;
    const characters = findUnsupportedCharacters(value);
    if (characters.length) issues.push({ field, label, characters });
  }
  return issues;
}

export function encodingWarnings(display: Partial<MawbDisplay>): string[] {
  return findEncodingIssues(display).map(
    (issue) =>
      `${issue.label} 含不支援字元「${issue.characters.join(' ')}」，PDF 會顯示為「?」`,
  );
}
