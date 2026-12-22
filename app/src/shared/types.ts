/** Core data model shared by the parser, the rule engine and the PDF renderer. */

export type BaseVariant = 'CNEE_ORANGE' | 'SHIPPER_ORIGINAL3' | 'PLAIN';

export interface FlightRow {
  rowNumber: number;
  /** Normalised 11-digit MAWB number. */
  mawb: string;
  destination: string;
  flightNo: string;
  /** ISO date (yyyy-mm-dd). */
  flightDate: string;
  pieces: number;
  grossWeight: number;
  cbm: number;
  /** 計費重量 (may be empty in the flight plan). */
  chargeableWeight: number | null;
  shipper: string;
  consignee: string;
  /** Handling Information column, printed verbatim (box 27). */
  handlingInfo: string;
  /** 特敏和保稅區 column, used only for rule based augmentation. */
  specialInstructions: string;
  notify: string;
  marks: string;
  commodity: string;
}

export interface ListingLine {
  mawb: string;
  destination: string;
  pieces: number;
  weight: number;
  cbm: number;
  /** P = prepack, X = loose, B = bulk. */
  type: string;
  uld: string;
  contour: string;
  remark: string;
}

export interface ListingBlock {
  mawb: string;
  lines: ListingLine[];
  /** MAWB pieces: a prepack counts as 1, otherwise the line pieces are summed. */
  totalPieces: number;
  totalWeight: number;
  cbm: number;
  firstType: string;
}

export interface ChargeLine {
  label: string;
  /** Formatted value, e.g. "HKD 42.00" or "AS ARRANGED". */
  amount: string;
  /** Numeric value used for totals, null when the amount is textual. */
  value: number | null;
}

export interface MawbDocument {
  mawb: { digits: string; prefix: string; suffix: string };
  flight: {
    no: string;
    dateIso: string;
    destination: string;
    destinationName: string;
    carrierCode: string;
  };
  /** Airport of departure (printed in the top boxes). */
  origin: { code: string; city: string };
  carrier: {
    name: string;
    issuingCarrier: string;
    iataCode: string;
    iataAccount: string;
    raCode: string;
    signatureName: string;
    signatureCompany: string;
  };
  parties: { shipper: string; consignee: string; notifyText: string };
  handling: string;
  /** P51 statement such as the security charge wording. */
  chargeStatement: string;
  pieces: number;
  grossWeight: number;
  chargeableWeight: number | null;
  rateClass: string;
  rate: number | null;
  freightAmount: number | null;
  /** Textual freight value such as "AS ARRANGED" / "AS AGREED". */
  freightText: string | null;
  agentCharges: ChargeLine[];
  carrierCharges: ChargeLine[];
  totalOther: number | null;
  totalOtherText: string | null;
  totalPrepaid: number | null;
  totalPrepaidText: string | null;
  commodity: string;
  /** Fixed notations printed in the declared value / insurance boxes. */
  notations: { nvd: string; declaredValue: string; insurance: string };
  statements: {
    prepaid: string;
    ts: string;
    /** Security surcharge wording printed at the bottom of Other Charges. */
    security: string;
    slac: string;
    loadingHeading: string;
    loading: string[];
  };
  executed: { dateIso: string; place: string };
  currency: string;
  /** Non blocking problems detected while building the document. */
  warnings: string[];
}

/** Display ready strings, keyed by the field id used in the PDF layout. */
export interface MawbDisplay {
  prefix: string;
  originTop: string;
  suffixTop: string;
  prefixTopRight: string;
  suffixTopRight: string;
  prefixBottom: string;
  suffixBottom: string;
  shipper: string;
  consignee: string;
  notify: string;
  carrierName: string;
  prepaidStatement: string;
  issuingCarrier: string;
  iataCode: string;
  originCity: string;
  destCode: string;
  carrierCode: string;
  currency: string;
  wtPpd: string;
  otherPpd: string;
  nvd: string;
  declaredValue: string;
  insurance: string;
  destName: string;
  flightNo: string;
  flightDate: string;
  handling: string;
  pieces: string;
  grossWeight: string;
  rateClass: string;
  chargeableWeight: string;
  rate: string;
  freightTotal: string;
  commodity: string;
  tsStatement: string;
  slac: string;
  loadingHeading: string;
  loading: string;
  chargeStatement: string;
  /** Security surcharge sentence (centred at the bottom of Other Charges). */
  securityStatement: string;
  agent1Label: string;
  agent1Amount: string;
  agent2Label: string;
  agent2Amount: string;
  agent3Label: string;
  agent3Amount: string;
  carrier1Label: string;
  carrier1Amount: string;
  carrier2Label: string;
  carrier2Amount: string;
  carrier3Label: string;
  carrier3Amount: string;
  freightage: string;
  totalOther: string;
  totalPrepaid: string;
  signatureName: string;
  signatureCompany: string;
  executedDate: string;
  executedPlace: string;
  raCode: string;
}
