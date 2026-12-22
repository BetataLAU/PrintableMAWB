/** Destination names and TACT rates ported from the VBA Select Case blocks. */

export interface DestinationRule {
  name: string;
  /** HKD per kg. null = no rate configured (the VBA showed a message box). */
  rate: number | null;
}

export const DESTINATIONS: Record<string, DestinationRule> = {
  BHX: { name: 'BIRMINGHAM', rate: 67.03 },
  BUD: { name: 'BUDAPEST', rate: 36 },
  EMA: { name: 'NOTTINGHAM', rate: 67.03 },
  JFK: { name: 'NEW YORK', rate: 48.12 },
  LAX: { name: 'LOS ANGELES', rate: 41.9 },
  LCA: { name: 'LARNACA', rate: 50.19 },
  LGG: { name: 'LIEGE', rate: 36 },
  LHR: { name: 'LONDON', rate: 66.74 },
  MAD: { name: 'MADRID', rate: 36 },
  MIA: { name: 'MIAMI', rate: null },
  ORD: { name: 'CHICAGO', rate: 47.06 },
  OST: { name: 'OSTEND-BRUGGE,OOSTENDE', rate: 36 },
  STN: { name: 'STANSTED', rate: 66.74 },
  TLV: { name: 'TEL AVIV YAFO', rate: 49.98 },
};
