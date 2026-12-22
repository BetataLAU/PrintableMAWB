/** Flight plan fields shared by the parser, the server and the mapping UI. */

export type FlightField =
  | 'mawb'
  | 'destination'
  | 'flightNo'
  | 'flightDate'
  | 'pieces'
  | 'grossWeight'
  | 'cbm'
  | 'chargeableWeight'
  | 'shipper'
  | 'consignee'
  | 'handlingInfo'
  | 'specialInstructions'
  | 'notify'
  | 'marks'
  | 'commodity';

export const FLIGHT_FIELDS: FlightField[] = [
  'mawb',
  'destination',
  'flightNo',
  'flightDate',
  'pieces',
  'grossWeight',
  'cbm',
  'chargeableWeight',
  'shipper',
  'consignee',
  'handlingInfo',
  'specialInstructions',
  'notify',
  'marks',
  'commodity',
];

export const FLIGHT_FIELD_LABELS: Record<FlightField, string> = {
  mawb: '總提運單號',
  destination: '目的站',
  flightNo: '航班號',
  flightDate: '航班日期',
  pieces: '件數',
  grossWeight: '毛重',
  cbm: '體積',
  chargeableWeight: '計費重量',
  shipper: 'Shipper',
  consignee: 'Consignee',
  handlingInfo: 'Handling Information',
  specialInstructions: '特敏和保稅區',
  notify: 'Notify',
  marks: 'Marks',
  commodity: '品名',
};

export const FLIGHT_FIELD_TAGS: Record<FlightField, string> = {
  mawb: 'MAWB#',
  destination: 'DEST',
  flightNo: 'FLIGHT#',
  flightDate: 'DATE',
  pieces: 'PCS',
  grossWeight: 'GW',
  cbm: 'CBM',
  chargeableWeight: 'CW',
  shipper: 'SHIPPER',
  consignee: 'CNEE',
  handlingInfo: 'HANDLING',
  specialInstructions: '特敏',
  notify: 'NOTIFY',
  marks: 'MARKS',
  commodity: 'COMMODITY',
};

/** Normalised header aliases ported from the original workbook. */
export const FLIGHT_FIELD_ALIASES: Record<FlightField, string[]> = {
  mawb: ['總提運單號', '总提运单号', 'mawb', 'mawb#', 'masterawb', '提單號', '提单号'],
  destination: ['目的站', 'dest', 'destination', '目的港'],
  flightNo: ['航班號', '航班号', 'flightno', 'flight', '航班'],
  flightDate: ['航班日期', 'flightdate', 'date', '日期'],
  pieces: ['預報件數', '预报件数', '件數', '件数', 'pieces', 'pcs'],
  grossWeight: ['預報毛重', '预报毛重', '毛重', 'grossweight', 'gw'],
  cbm: ['預報體積', '预报体积', '體積', '体积', 'cbm', 'volume'],
  chargeableWeight: ['計費重量', '计费重量', 'chargeableweight', 'cw'],
  shipper: ['shippersnameandaddress', 'shipper', '發貨人', '发货人'],
  consignee: ['consigneesnameandaddress', 'consignee', '收貨人', '收货人'],
  handlingInfo: ['handlinginformation', 'handling', 'handlinginfo'],
  specialInstructions: ['特敏和保稅區', '特敏和保税区', '特敏'],
  notify: ['notify', 'notifyparty'],
  marks: ['marks', '嘜頭', '唛头'],
  commodity: ['natureandquantityofgoods', 'commodity', '品名'],
};
