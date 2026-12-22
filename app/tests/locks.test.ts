import { describe, expect, it } from 'vitest';
import { addDestination } from '../src/shared/settings/destinations';
import { isFuelRowLocked, lockRowsForSave, toggleFuelRowLock } from '../src/shared/settings/locks';
import { migrateSettings } from '../src/shared/settings/migrate';
import { seedSettings } from '../src/shared/settings/seed';
import type { FuelRateRow, Settings } from '../src/shared/settings/types';
import { validateSettings } from '../src/shared/settings/validate';

const NOW = '2026-10-25T00:00:00.000Z';

const UNLOCKED: FuelRateRow = {
  id: 'fuel_1',
  airline: '157',
  effectiveFrom: '2026-10-01',
  shortHaul: 1,
  mediumHaul: 2,
  longHaul: 3,
  editable: true,
};

const LOCKED: FuelRateRow = {
  id: 'fuel_2',
  airline: '157',
  effectiveFrom: '2026-09-01',
  shortHaul: 1.5,
  mediumHaul: 2.5,
  longHaul: 3.5,
};

/** Seed + one unlocked / one locked fuel row + one unlocked destination. */
function settingsWithRows(): Settings {
  const settings = seedSettings(NOW);
  settings.fuel = [UNLOCKED, LOCKED];
  settings.rates.editable = { STN: true };
  return settings;
}

describe('fuel row lock', () => {
  it('treats a row without the unlock flag as locked', () => {
    expect(isFuelRowLocked(LOCKED)).toBe(true);
    expect(isFuelRowLocked(UNLOCKED)).toBe(false);
    expect(isFuelRowLocked({ ...LOCKED, editable: false })).toBe(true);
  });

  it('flips one row and leaves the others untouched', () => {
    const start = settingsWithRows();
    const next = toggleFuelRowLock(start, 'fuel_2');
    expect(next.fuel.find((row) => row.id === 'fuel_2')?.editable).toBe(true);
    // fuel_1 was already unlocked and must stay that way.
    expect(next.fuel.find((row) => row.id === 'fuel_1')?.editable).toBe(true);
    // The input settings are never mutated.
    expect(start.fuel.find((row) => row.id === 'fuel_2')?.editable).toBeUndefined();
  });

  it('locks a row again when the button is pressed twice', () => {
    const start = settingsWithRows();
    const unlocked = toggleFuelRowLock(start, 'fuel_2');
    const relocked = toggleFuelRowLock(unlocked, 'fuel_2');
    const row = relocked.fuel.find((item) => item.id === 'fuel_2')!;
    expect('editable' in row).toBe(false);
    expect(isFuelRowLocked(row)).toBe(true);
  });
});

describe('lockRowsForSave', () => {
  it('locks every fuel row and every destination rate', () => {
    const next = lockRowsForSave(settingsWithRows());
    expect(next.fuel.every(isFuelRowLocked)).toBe(true);
    expect(next.rates.editable).toEqual({});
  });

  it('keeps the rates and leaves the input settings untouched', () => {
    const start = settingsWithRows();
    const next = lockRowsForSave(start);
    expect(next.fuel.map((row) => [row.airline, row.effectiveFrom, row.longHaul])).toEqual(
      start.fuel.map((row) => [row.airline, row.effectiveFrom, row.longHaul]),
    );
    expect(next.rates.iata).toBe(start.rates.iata);
    expect('editable' in next.fuel[0]!).toBe(false);
    expect(start.fuel[0]!.editable).toBe(true);
  });

  it('also locks a destination that was added in this session', () => {
    const added = addDestination(seedSettings(NOW), 'AMS', 'AMSTERDAM');
    expect(added.rates.editable.AMS).toBe(true);
    expect(lockRowsForSave(added).rates.editable).toEqual({});
  });

  it('keeps the saved settings valid', () => {
    expect(validateSettings(lockRowsForSave(settingsWithRows())).errors).toEqual([]);
  });

  it('stays locked after a save + reload round trip', () => {
    const stored = JSON.parse(JSON.stringify(lockRowsForSave(settingsWithRows()))) as Settings;
    const reloaded = migrateSettings(stored);
    expect(reloaded.fuel.every(isFuelRowLocked)).toBe(true);
    expect(reloaded.rates.editable).toEqual({});
  });

  it('rejects a non-boolean fuel lock flag', () => {
    const broken = settingsWithRows();
    broken.fuel[0] = { ...broken.fuel[0]!, editable: 'yes' as unknown as boolean };
    expect(validateSettings(broken).errors.join(' ')).toContain(
      '燃油價格第 1 列 鎖定狀態必須是 true/false',
    );
  });
});
