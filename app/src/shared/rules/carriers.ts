/** Airline / agent tables ported from CAINIAO_PrintableMAWB.bas. */

export interface CarrierRule {
  /** Printed in box Z3 (Issued by). */
  carrierName: string;
  /** Printed in box A15 (Issuing Carrier's Agent Name and City). */
  issuingCarrier: string;
  /** Printed in box A19 (Agent's IATA Code). */
  iataCode: string;
  /** Printed in box K19 when the airline needs an account code. */
  iataAccount: string;
}

export const CARRIERS: Record<string, CarrierRule> = {
  '65': {
    carrierName: 'SAUDI ARABIAN AIRLINES',
    issuingCarrier: 'WORLDWIDE PARTNER LOGISTICS CO LTD / HKG',
    iataCode: '1337344-0006',
    iataAccount: '',
  },
  '71': {
    carrierName: 'ETHIOPIAN AIRLINES GROUP\nADDIS ABABA, ETHIOPIA',
    issuingCarrier: 'DSV AIR & SEA LTD / HKG',
    iataCode: '13-3 0621/0002',
    iataAccount: '',
  },
  '157': {
    carrierName: 'QATAR AIRWAYS',
    issuingCarrier: 'AIR GLOBAL LIMITED / HKG',
    iataCode: '13-3-0182 0000',
    iataAccount: '',
  },
  '172': {
    carrierName: 'CARGOLUX AIRLINES INTERNATIONAL\nLUXEMBOURG L-2990 LUXEMBOURG',
    issuingCarrier: 'CARGO-PARTNER LOGISTICS LTD / HKG',
    iataCode: '1330815',
    iataAccount: '',
  },
  '180': {
    carrierName: 'KOREAN AIR LINES CO LTD',
    issuingCarrier: 'UPS SCS (ASIA) LTD / HKG',
    iataCode: '13-3-0333',
    iataAccount: '',
  },
  '223': {
    carrierName:
      'ONE AIR LTD\nBECKETTS PLACE, 1 HAMPTON WICK KINGSTON-UPON-THAMES, SURREY KT1 4EQ, UNITED KINGDOM',
    issuingCarrier: 'AIR GLOBAL LIMITED / HKG',
    iataCode: '13-3-0182 0000',
    iataAccount: '',
  },
  '233': {
    carrierName:
      'ATLAS AIR INC.\n2000 WESTCHESTER AVENUE PURCHASE, New York, NY 10577 UNITED STATES',
    issuingCarrier: 'AIR GLOBAL LTD / HKG',
    iataCode: '13-3 0182',
    iataAccount: '13-3-0182-0000',
  },
  '317': {
    carrierName: 'AIR ATLANTA ICELANDIC',
    issuingCarrier: 'AIR GLOBAL LIMITED / HKG',
    iataCode: '13-3-0182 0000',
    iataAccount: '',
  },
  '369': {
    carrierName: 'ATLAS AIR,INC.\n2000 WESTCHESTER AVENUE PURCHASE,NEW YORK UNITED STATES',
    issuingCarrier: 'AIR GLOBAL LIMITED / HKG',
    iataCode: '13-3-0182 0000',
    iataAccount: '',
  },
  '406': {
    carrierName: 'UPS AIR CARGO\n1400 NORTH HURSTBOURNE PARKWAY LOUISVILLE KY 40223 US',
    issuingCarrier: 'UPS SCS (ASIA) LTD / HKG',
    iataCode: '13-3-0333/0003',
    iataAccount: '',
  },
  '485': {
    carrierName: 'ASTRAL AVIATION',
    issuingCarrier: 'AIR GLOBAL LIMITED / HKG',
    iataCode: '13-3-0182 0000',
    iataAccount: '',
  },
  '488': {
    carrierName: 'MY FREIGHTER LLC',
    issuingCarrier: 'AIR GLOBAL LIMITED / HKG',
    iataCode: '13-3-0182 0000',
    iataAccount: '',
  },
  '501': {
    carrierName:
      'SILK WAY WEST AIRLINES LLC\nHEYDAR ALIYEV INTERNATIONAL AIRPORT\nBAKU, AZ1044, AZERBAIJAN',
    issuingCarrier: 'DSV AIR & SEA LTD / HKG',
    iataCode: '13-3 0621/0002',
    iataAccount: '',
  },
  '574': {
    carrierName: 'AIR ATLANTA ICELANDIC',
    issuingCarrier: 'AIR GLOBAL LIMITED / HKG',
    iataCode: '13-3-0182 0000',
    iataAccount: '',
  },
  '586': {
    carrierName: 'EUROAVIA AIRLINES',
    issuingCarrier: 'AIR GLOBAL LIMITED / HKG',
    iataCode: '13-3-0182 0000',
    iataAccount: '',
  },
  '756': {
    carrierName: 'ASL AIRLINES BELGIUM',
    issuingCarrier: 'AIR GLOBAL LIMITED / HKG',
    iataCode: '13-3-0182 0000',
    iataAccount: '',
  },
  '763': {
    carrierName: 'MAERSK AIR CARGO A/S\nLYNGBY HOVEDGADE 85 2800, KOGENS LYNGBY, DENMARK',
    issuingCarrier: 'AIR GLOBAL LIMITED / HKG',
    iataCode: '13-3-0182 0000',
    iataAccount: '',
  },
  '828': {
    carrierName:
      'HONG KONG AIR CARGO CARRIER LTD\nUNIT 1210-1218, 12/F, TOWER 2, KOWLOON COMMERCE CENTRE, 51 KWAI CHEONG ROAD, KWAI CHUNG, NEW TERRORIES, HONG KONG',
    issuingCarrier: 'DONGNAM WAREHOUSE LIMITED / HKG',
    iataCode: '',
    iataAccount: '',
  },
  '933': {
    carrierName: 'NIPPON CARGO AIRLINES CO LTD',
    issuingCarrier: 'UPS SCS (ASIA) LTD / HKG',
    iataCode: '13-3-0333',
    iataAccount: '',
  },
};

export interface SignatureRule {
  raCode: string;
  signatureName: string;
  signatureCompany: string;
}

export const SIGNATURES: Record<string, SignatureRule> = {
  'AWOT GLOBAL EXPRESS (HK) LTD / HKG': {
    raCode: 'RA20802',
    signatureName: 'SPX',
    signatureCompany: 'RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD.',
  },
  'AIR GLOBAL LIMITED / HKG': {
    raCode: 'RA20371',
    signatureName: 'SPX',
    signatureCompany: 'RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD.',
  },
  'CARGO-PARTNER LOGISTICS LTD / HKG': {
    raCode: 'RA11370',
    signatureName: 'SPX',
    signatureCompany: 'RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD.',
  },
  'DONGNAM WAREHOUSE LIMITED / HKG': {
    raCode: 'RA32805',
    signatureName: 'SPX',
    signatureCompany: 'RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD.',
  },
  'DSV AIR & SEA LTD / HKG': {
    raCode: 'RA03854',
    signatureName: 'SPX',
    signatureCompany: 'AIR GLOBAL LIMITED.',
  },
  'WORLDWIDE PARTNER LOGISTICS CO LTD / HKG': {
    raCode: 'RA28490',
    signatureName: 'SPX',
    signatureCompany: 'RICH-SALE INTERNATIONAL TRANSPORTATION CO LTD.',
  },
  'UPS SCS (ASIA) LTD / HKG': {
    raCode: 'RA01325',
    signatureName: 'SPX',
    signatureCompany: 'AIR GLOBAL LIMITED',
  },
};

/**
 * Signature block for an issuing carrier.
 * 488 (C6) prints AIR GLOBAL LIMITED instead of RICH-SALE (VBA override).
 */
export function signatureFor(issuingCarrier: string, prefix: string): SignatureRule {
  const base = SIGNATURES[issuingCarrier] ?? {
    raCode: '',
    signatureName: 'SPX',
    signatureCompany: '',
  };
  if (prefix === '488') {
    return { ...base, signatureCompany: 'AIR GLOBAL LIMITED' };
  }
  return base;
}
