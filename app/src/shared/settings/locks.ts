/**
 * Row-level locks for the rate tables.
 *
 * Both the fuel surcharge rows and the TACT rates are either 已鎖 (read-only) or
 * 可修改. Unlocking is always an explicit per-row action and saving freezes the
 * whole table again, so the stored settings always come back locked.
 */

import type { FuelRateRow, Settings } from './types';

/** Fuel rows are locked unless the unlock flag is explicitly set. */
export function isFuelRowLocked(row: FuelRateRow): boolean {
  return row.editable !== true;
}

/** Flips one fuel row between 已鎖 and 可修改 (other rows keep their state). */
export function toggleFuelRowLock(settings: Settings, id: string): Settings {
  return {
    ...settings,
    fuel: settings.fuel.map((row) => {
      if (row.id !== id) return row;
      return isFuelRowLocked(row) ? { ...row, editable: true } : lockFuelRow(row);
    }),
  };
}

/** Locks one fuel row (`editable` removed; absent = 已鎖). */
function lockFuelRow(row: FuelRateRow): FuelRateRow {
  if (row.editable === undefined) return row;
  const { editable: _unlocked, ...locked } = row;
  return locked;
}

/**
 * Called right before a save: every fuel row and every destination rate becomes
 * 已鎖 (`rates.editable` is emptied). Returns a new object; the input is untouched.
 */
export function lockRowsForSave(settings: Settings): Settings {
  return {
    ...settings,
    fuel: settings.fuel.map(lockFuelRow),
    rates: { ...settings.rates, editable: {} },
  };
}
