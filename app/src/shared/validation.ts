import type { FlightRow } from './types';

/**
 * Flight plan fields that are still empty on a row. Such rows are usually
 * bookings that have a MAWB number but no shipper/weight yet.
 */
export function findFlightPlanIssues(row: FlightRow): string[] {
  const missing: string[] = [];
  if (!row.shipper.trim()) missing.push('Shipper');
  if (!row.consignee.trim()) missing.push('Consignee');
  if (row.pieces <= 0) missing.push('件數');
  if (row.grossWeight <= 0) missing.push('毛重');
  return missing;
}

export function isFlightPlanRowComplete(row: FlightRow): boolean {
  return findFlightPlanIssues(row).length === 0;
}

export function describeFlightPlanIssues(row: FlightRow): string | null {
  const missing = findFlightPlanIssues(row);
  if (missing.length === 0) return null;
  return `航班表資料不完整（${missing.join('、')}），請確認這張 MAWB 是否屬於本班。`;
}
