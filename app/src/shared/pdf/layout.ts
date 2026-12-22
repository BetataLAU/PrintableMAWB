import type { MawbDisplay } from '../types';

/**
 * The sample outcome was re-laid-out by iLovePDF: its artwork (and the stamped
 * text) is scaled relative to the original base PDF.  Fitting 77 base labels
 * (max residual 0.001 pt) gives this exact reference -> base transform, so the
 * coordinates measured from the sample can be mapped onto our base.
 */
export const REF_TO_BASE = {
  scaleX: 1.063902,
  offsetX: -0.9036,
  scaleY: 1.059266,
  offsetY: -14.0805,
} as const;

/** Measured from the sample: Arial 8.76 pt with 10.575 pt leading. */
const REF_FONT_SIZE = 8.76;
const REF_LEADING = 10.575;

export const BASE_FONT_SIZE = REF_FONT_SIZE * REF_TO_BASE.scaleY;
export const BASE_LEADING = REF_LEADING * REF_TO_BASE.scaleY;

export type Align = 'left' | 'center' | 'right';

export interface FieldSpec {
  key: keyof MawbDisplay;
  align: Align;
  /** Left edge for left aligned fields. */
  x?: number;
  /** Centre for centred fields. */
  center?: number;
  /** Right edge for right aligned fields. */
  right?: number;
  /** Baseline of the first line (PDF user space, base PDF coordinates). */
  y: number;
  maxWidth: number;
  maxLines: number;
  leading: number;
  size: number;
}

function toBaseX(x: number): number {
  return x * REF_TO_BASE.scaleX + REF_TO_BASE.offsetX;
}

function toBaseY(y: number): number {
  return y * REF_TO_BASE.scaleY + REF_TO_BASE.offsetY;
}

function single(
  key: keyof MawbDisplay,
  x: number,
  y: number,
  extra: Partial<FieldSpec> = {},
): FieldSpec {
  return {
    key,
    align: 'left',
    x: toBaseX(x),
    y: toBaseY(y),
    maxWidth: 255,
    maxLines: 1,
    leading: BASE_LEADING,
    size: BASE_FONT_SIZE,
    ...extra,
  };
}

function block(
  key: keyof MawbDisplay,
  x: number,
  y: number,
  maxWidth: number,
  maxLines: number,
): FieldSpec {
  return single(key, x, y, { maxWidth: maxWidth * REF_TO_BASE.scaleX, maxLines });
}

function rightAligned(key: keyof MawbDisplay, right: number, y: number): FieldSpec {
  return single(key, 0, y, { align: 'right', right: toBaseX(right) });
}

function centred(key: keyof MawbDisplay, center: number, y: number, maxWidth = 255): FieldSpec {
  return single(key, 0, y, {
    align: 'center',
    center: toBaseX(center),
    maxWidth: maxWidth * REF_TO_BASE.scaleX,
  });
}

/**
 * Coordinates measured from Outcome Sample/157-69001925+001.pdf with pdfjs.
 * Values below are the raw sample coordinates; single()/block() map them.
 */
export const FIELDS: FieldSpec[] = [
  // Header (3 x MAWB number blocks)
  single('prefix', 36.89, 759.71),
  single('originTop', 60.41, 759.71),
  single('suffixTop', 86.02, 759.71),
  single('prefixTopRight', 450.5, 759.71),
  single('suffixTopRight', 474.47, 759.71),
  single('prefixBottom', 450.5, 56.61),
  single('suffixBottom', 474.47, 56.61),

  // Shipper / consignee / notify
  block('shipper', 32.66, 737.49, 248, 5),
  block('consignee', 32.66, 670.64, 248, 5),
  block('notify', 32.66, 319.34, 360, 5),

  // Carrier blocks
  block('carrierName', 347.33, 737.49, 200, 5),
  block('prepaidStatement', 289.39, 606.62, 250, 5),
  block('issuingCarrier', 32.66, 590.17, 248, 1),
  single('iataCode', 32.66, 556.19),

  // Routing
  single('originCity', 32.66, 532.58),
  single('destCode', 32.66, 505.79),
  single('carrierCode', 71.1, 505.79),
  single('currency', 284.69, 505.79),
  single('wtPpd', 319.49, 505.79),
  single('otherPpd', 345.68, 505.79),
  single('nvd', 410.06, 505.79),
  single('declaredValue', 475.41, 505.79),
  single('destName', 32.66, 485.71),
  single('flightNo', 165.54, 485.71),
  single('flightDate', 221.37, 485.71),
  single('insurance', 317.02, 485.71),

  // Handling and cargo
  block('handling', 32.66, 461.86, 520, 3),
  single('pieces', 32.66, 399.34),
  single('grossWeight', 58.27, 399.34),
  single('rateClass', 118.91, 399.34),
  single('chargeableWeight', 191.18, 399.34),
  single('rate', 239.35, 399.34),
  single('freightTotal', 310.3, 399.34),
  block('commodity', 397.02, 398.87, 145.5, 12),
  single('tsStatement', 32.66, 383.95, { maxWidth: 520 * REF_TO_BASE.scaleX }),
  single('slac', 32.66, 373.26),
  single('loadingHeading', 32.66, 362.57),
  block('loading', 32.66, 351.88, 360, 8),
  // P51: estimated from the row grid (row 50/51, 12pt each); not present in the sample.
  block('chargeStatement', 32.66, 190.2, 520, 2),
  // Security surcharge sentence: bottom of the Other Charges cell, centred.
  centred('securityStatement', 386.5, 196, 330),
];

/** Other charges block: three rows, agent (left) and carrier (right) columns. */
export const CHARGE_ROWS = [233.43, 222.74, 212.05].map(toBaseY);
export const AGENT_LABEL_RIGHT = toBaseX(285.89);
export const AGENT_AMOUNT_X = toBaseX(289.39);
export const CARRIER_LABEL_RIGHT = toBaseX(419.12);
export const CARRIER_AMOUNT_X = toBaseX(422.63);

export const CHARGE_FIELDS: FieldSpec[] = CHARGE_ROWS.flatMap((y, index) => {
  const suffix = String(index + 1);
  return [
    { ...rightAligned(`agent${suffix}Label` as keyof MawbDisplay, 285.89, 0), y },
    { ...single(`agent${suffix}Amount` as keyof MawbDisplay, 289.39, 0), y },
    { ...rightAligned(`carrier${suffix}Label` as keyof MawbDisplay, 419.12, 0), y },
    { ...single(`carrier${suffix}Amount` as keyof MawbDisplay, 422.63, 0), y },
  ];
});

export const TOTAL_FIELDS: FieldSpec[] = [
  single('freightage', 32.66, 233.43),
  single('totalOther', 32.66, 141.69),
  single('totalPrepaid', 32.66, 96.11),
  centred('signatureName', 380.38, 142.04, 300),
  centred('signatureCompany', 380.07, 131.35, 330),
  centred('executedDate', 272.56, 85.39, 90),
  centred('executedPlace', 358.0, 85.39, 90),
  centred('raCode', 500.68, 85.39, 60),
];

export const ALL_FIELDS: FieldSpec[] = [...FIELDS, ...CHARGE_FIELDS, ...TOTAL_FIELDS];

