/** Number formatting that matches the Excel cell formats on the MAWB template. */

export function roundUp1(value: number): number {
  return Math.ceil(value * 10 - 1e-9) / 10;
}

export function round2(value: number): number {
  return Math.round((value + Number.EPSILON) * 100) / 100;
}

export function money(value: number): string {
  const fixed = round2(value).toFixed(2);
  const [whole, decimals] = fixed.split('.');
  const grouped = (whole ?? '0').replace(/\B(?=(\d{3})+(?!\d))/gu, ',');
  return `HKD ${grouped}.${decimals}`;
}

/** Gross / chargeable weight cell format: 0.0"K". */
export function weightWithK(value: number): string {
  return `${value.toFixed(1)}K`;
}

export function chargeableWeight(value: number): string {
  return value.toFixed(1);
}

export function cbm(value: number): string {
  const rounded = Math.round(value * 1000) / 1000;
  return String(rounded);
}

export function rateAmount(value: number): string {
  return money(value);
}
