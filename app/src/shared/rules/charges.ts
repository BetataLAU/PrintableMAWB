/**
 * Other-charges configuration per airline prefix.
 * Mirrors the big Select Case in CAINIAO_PrintableMAWB.bas (OtherCharges).
 */

export type ChargeFormula =
  | { kind: 'fixed'; value: number }
  /** G.W. × rate (terminal handling etc.). */
  | { kind: 'grossWeight'; rate: number }
  /** C.W. × rate. */
  | { kind: 'chargeableWeight'; rate: number }
  /** C.W. × the airline's fuel rate for the flight date / haul. */
  | { kind: 'fuel' }
  /** C.W. × rate, or a printed statement at the bottom of Other Charges. */
  | { kind: 'security'; rate: number; asStatement: boolean; statement: string }
  | { kind: 'tc' }
  | { kind: 'text'; value: string }
  | { kind: 'manual' };

export interface ChargeLineRule {
  label: string;
  formula: ChargeFormula;
}

export interface ChargeRule {
  /** Left column (Q47..U49), up to three rows. */
  agent: (ChargeLineRule | null)[];
  /** Right column (AB47..AF49), up to three rows. */
  carrier: (ChargeLineRule | null)[];
  /** Statement printed in P51. */
  statement?: string;
  /** Extra wording printed in A40 (933 only). */
  remarkText?: string;
}

export const MYC_RATE = 5.17;

export const CHARGE_RULES: Record<string, ChargeRule> = {
  '65': {
    agent: [null, { label: 'MYC', formula: { kind: 'chargeableWeight', rate: MYC_RATE } }, null],
    carrier: [
      { label: 'TCC:', formula: { kind: 'chargeableWeight', rate: 1.48 } },
      { label: 'MSC', formula: { kind: 'chargeableWeight', rate: 0.13 } },
      null,
    ],
    statement: 'WEIGHT CHARGE INCLUDES A SECURITY CHARGES OF HKD 1.80 PER KG',
  },
  '71': {
    agent: [
      { label: 'TCC:', formula: { kind: 'tc' } },
      { label: 'AWC', formula: { kind: 'fixed', value: 78 } },
      { label: 'CGC', formula: { kind: 'fixed', value: 78 } },
    ],
    carrier: [],
  },
  '157': {
    agent: [
      { label: 'AWC:', formula: { kind: 'fixed', value: 42 } },
      { label: 'CGC:', formula: { kind: 'fixed', value: 23.5 } },
      { label: 'RAC:', formula: { kind: 'fixed', value: 570 } },
    ],
    carrier: [
      { label: 'FEC:', formula: { kind: 'tc' } },
      { label: 'MYC:', formula: { kind: 'chargeableWeight', rate: 4.23 } },
      { label: 'XBC:', formula: { kind: 'chargeableWeight', rate: 2.5 } },
    ],
  },
  '172': {
    agent: [
      { label: 'TC:', formula: { kind: 'chargeableWeight', rate: 1.48 } },
      { label: 'MYC:', formula: { kind: 'chargeableWeight', rate: MYC_RATE } },
      { label: 'MW:', formula: { kind: 'chargeableWeight', rate: 2.25 } },
    ],
    carrier: [
      { label: 'ADC:', formula: { kind: 'fixed', value: 13 } },
      { label: 'CG:', formula: { kind: 'fixed', value: 15.6 } },
      { label: 'XD:', formula: { kind: 'chargeableWeight', rate: 0.8 } },
    ],
  },
  '180': {
    agent: [
      { label: 'ADC:', formula: { kind: 'fixed', value: 13 } },
      { label: 'CG:', formula: { kind: 'fixed', value: 5 } },
      null,
    ],
    carrier: [
      { label: 'TC:', formula: { kind: 'chargeableWeight', rate: 1.48 } },
      // VBA overwrites the AA48 label with this statement, keeping the MYC amount.
      {
        label: 'WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD 2.5/K',
        formula: { kind: 'chargeableWeight', rate: MYC_RATE },
      },
      null,
    ],
  },
  '223': {
    agent: [{ label: 'ADC:', formula: { kind: 'fixed', value: 13 } }, null, null],
    carrier: [{ label: 'TC:', formula: { kind: 'tc' } }, null, null],
  },
  '233': {
    agent: [{ label: '', formula: { kind: 'text', value: 'AS ARRANGED' } }, null, null],
    carrier: [],
  },
  '317': {
    agent: [{ label: 'ADC:', formula: { kind: 'fixed', value: 13 } }, null, null],
    carrier: [{ label: 'TC:', formula: { kind: 'tc' } }, null, null],
  },
  '369': {
    agent: [
      { label: 'ADC:', formula: { kind: 'fixed', value: 13 } },
      // VBA used flight plan column D * 5; that column no longer exists in the template.
      { label: 'CG:', formula: { kind: 'manual' } },
      null,
    ],
    carrier: [
      { label: 'TC:', formula: { kind: 'tc' } },
      { label: 'SSC:', formula: { kind: 'chargeableWeight', rate: 2.5 } },
      null,
    ],
  },
  '406': {
    agent: [
      { label: 'ADC:', formula: { kind: 'fixed', value: 13 } },
      { label: 'CG:', formula: { kind: 'fixed', value: 5 } },
      null,
    ],
    carrier: [{ label: 'TC:', formula: { kind: 'chargeableWeight', rate: 1.48 } }, null, null],
  },
  '485': {
    agent: [{ label: '', formula: { kind: 'text', value: 'AS ARRANGED' } }, null, null],
    carrier: [],
  },
  '488': {
    agent: [{ label: '', formula: { kind: 'text', value: 'AS ARRANGED' } }, null, null],
    carrier: [],
  },
  '501': {
    agent: [
      { label: 'TC:', formula: { kind: 'tc' } },
      { label: 'MYC:', formula: { kind: 'chargeableWeight', rate: 4.2 } },
      null,
    ],
    carrier: [
      { label: 'AWC:', formula: { kind: 'fixed', value: 13 } },
      { label: 'SC:', formula: { kind: 'chargeableWeight', rate: 2.5 } },
      null,
    ],
  },
  '574': {
    agent: [{ label: 'ADC:', formula: { kind: 'fixed', value: 13 } }, null, null],
    carrier: [{ label: 'TC:', formula: { kind: 'tc' } }, null, null],
  },
  '586': {
    agent: [{ label: 'ADC:', formula: { kind: 'fixed', value: 13 } }, null, null],
    carrier: [{ label: 'TC:', formula: { kind: 'tc' } }, null, null],
  },
  '756': {
    agent: [{ label: 'ADC:', formula: { kind: 'fixed', value: 13 } }, null, null],
    carrier: [{ label: 'TC:', formula: { kind: 'chargeableWeight', rate: 1.48 } }, null, null],
  },
  '763': {
    agent: [{ label: 'ADC:', formula: { kind: 'fixed', value: 13 } }, null, null],
    carrier: [{ label: 'TC:', formula: { kind: 'chargeableWeight', rate: 1.48 } }, null, null],
  },
  '828': {
    agent: [
      { label: 'AWC:', formula: { kind: 'fixed', value: 13 } },
      { label: 'MYC', formula: { kind: 'chargeableWeight', rate: MYC_RATE } },
      null,
    ],
    carrier: [{ label: 'TCC:', formula: { kind: 'chargeableWeight', rate: 1.48 } }, null, null],
    statement: 'WEIGHT CHARGE INCLUDES A SECURITY CHARGES OF HKD 3.0 PER KG.',
  },
  '933': {
    agent: [
      { label: 'ADC:', formula: { kind: 'fixed', value: 13 } },
      { label: 'CG:', formula: { kind: 'fixed', value: 5 } },
      null,
    ],
    carrier: [
      { label: 'TC:', formula: { kind: 'chargeableWeight', rate: 1.48 } },
      { label: 'MYC:', formula: { kind: 'chargeableWeight', rate: MYC_RATE } },
      null,
    ],
    statement: 'WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD 2.0/K',
    remarkText:
      "THIS IS A SHIPPER'S/AGENTS LOADED&COUNTED CONSIGNMENT THE SHPR/AGENT RELEASE THE CARRIERS RESPONSIBILITY & LIABILITY OF ANY DAMAGE & CORRECTNESS OF TTL NO OF PIECE CONTAINED EXCEPT RESULTING FM THE WILLFUL MISCONDUCT/GROSS NEGIGENCE OF NCA.",
  },
};

/** Weight charge rate per kg, depending on the pre-declaration type. */
export function tcRate(type: string, prefix: string): number {
  const isBulk = type.trim().toUpperCase() === 'B';
  if (prefix === '71') return isBulk ? 1.7 : 1.5;
  return isBulk ? 1.68 : 1.48;
}

