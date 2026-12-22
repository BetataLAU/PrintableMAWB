/** Client-side search helper for the LOT list. */

export interface LotSearchFields {
  label: string;
  flightNo: string;
  flightDate: string;
  destinations: string[];
}

/** Matches label / flight number / ISO date / any destination, case-insensitive. */
export function matchesLotQuery(lot: LotSearchFields, query: string): boolean {
  const needle = query.trim().toLowerCase();
  if (!needle) return true;
  const haystack = [lot.label, lot.flightNo, lot.flightDate, ...lot.destinations]
    .join(' ')
    .toLowerCase();
  return haystack.includes(needle);
}

export interface HighlightSegment {
  text: string;
  match: boolean;
}

/**
 * Splits text into matched / unmatched segments (case-insensitive) so the UI
 * can wrap the hits in <mark> without using dangerouslySetInnerHTML.
 */
export function splitHighlight(text: string, query: string): HighlightSegment[] {
  const needle = query.trim().toLowerCase();
  if (!needle) return [{ text, match: false }];

  const haystack = text.toLowerCase();
  const segments: HighlightSegment[] = [];
  let start = 0;
  let index = haystack.indexOf(needle);

  while (index !== -1) {
    if (index > start) segments.push({ text: text.slice(start, index), match: false });
    segments.push({ text: text.slice(index, index + needle.length), match: true });
    start = index + needle.length;
    index = haystack.indexOf(needle, start);
  }
  if (start < text.length) segments.push({ text: text.slice(start), match: false });
  return segments;
}
