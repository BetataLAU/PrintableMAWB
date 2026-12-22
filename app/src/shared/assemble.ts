import { buildDisplay, buildMawb, type BuildOptions } from './buildMawb';
import { encodingWarnings } from './encoding';
import type { FlightRow, ListingBlock, MawbDisplay, MawbDocument } from './types';

export interface AssembledMawb {
  document: MawbDocument;
  /** Rule based display merged with the saved overrides. */
  display: MawbDisplay;
  /** Rule warnings plus characters the PDF cannot encode. */
  warnings: string[];
}

/** Builds one MAWB exactly the way the server does (rules + overrides + warnings). */
export function assembleMawb(
  row: FlightRow,
  listing: ListingBlock | null,
  overrides: Partial<MawbDisplay> = {},
  options: BuildOptions = {},
): AssembledMawb {
  const document = buildMawb(row, listing, options);
  const display = { ...buildDisplay(document), ...overrides };
  return { document, display, warnings: [...document.warnings, ...encodingWarnings(display)] };
}
