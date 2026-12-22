import type { FlightRow, ListingBlock } from '../../src/shared/types';

/** Fixture taken from Outcome Sample/157-69001925 MAWB.xlsx + HC HIN LISTING row 287. */
export const sampleRow: FlightRow = {
  rowNumber: 1,
  mawb: '15769001925',
  destination: 'STN',
  flightNo: 'QR8423',
  flightDate: '2026-10-16',
  pieces: 124,
  grossWeight: 1710,
  cbm: 12.32,
  chargeableWeight: null,
  shipper:
    '4PX EXPRESS CO., LTD\nG/F, NO.167-169 HOI BUN ROAD, KWUN TONG KOWLOON HONGKONG 2977 2900',
  consignee:
    'DFS WORLDWIDE\nUnit 7, Marlin Park, Central Way, Feltham, London, TW14 0XD BADGE: DNZ BI: ERX +44 208 867 0904 EORI GB979822356000',
  handlingInfo: 'TOTAL: (124) PACKAGES ONLY.\nBUP DO NOT BREAKDOWN.\nNO S.W.P.M.',
  specialInstructions: '',
  notify: 'SAME AS CNEE',
  marks: '/',
  commodity:
    'SPEAKER(851981),DRESS(610442),Eye cream(330499)/ NOT RESTRICTED,WITHOUT BATTERY  LIGHT(851220),( 46 CTNS LITHIUM ION BATTERY IN COMPLIANCE WITH SECTION II OF PI967 )',
};

export const sampleListing: ListingBlock = {
  mawb: '15769001925',
  totalPieces: 1,
  totalWeight: 1710,
  cbm: 12.32,
  firstType: 'P',
  lines: [
    {
      mawb: '15769001925',
      destination: 'STN',
      pieces: 124,
      weight: 1710,
      cbm: 12.32,
      type: 'P',
      uld: 'PMC88203QR',
      contour: 'H3',
      remark: '',
    },
  ],
};
