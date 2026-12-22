import { describe, expect, it } from 'vitest';
import {
  addDestination,
  deleteDestination,
  mergePending,
  pendingId,
  promotePending,
  renameDestination,
} from '../src/shared/settings/destinations';
import { seedSettings } from '../src/shared/settings/seed';

const NOW = '2026-10-24T00:00:00.000Z';
const base = seedSettings(NOW);

describe('addDestination', () => {
  it('adds an unlocked port with no rates', () => {
    const next = addDestination(base, 'AMS', 'AMSTERDAM');
    expect(next.destinations.AMS).toEqual({ name: 'AMSTERDAM', haul: 'long', country: '' });
    expect(next.rates.iata.AMS).toBeUndefined();
    expect(next.rates.editable.AMS).toBe(true);
  });

  it('keeps the country when one is given', () => {
    const next = addDestination(base, 'AMS', 'AMSTERDAM', 'long', 'NL');
    expect(next.destinations.AMS?.country).toBe('NL');
  });

  it('ignores duplicates and invalid codes', () => {
    expect(addDestination(base, 'STN', 'X')).toBe(base);
    expect(addDestination(base, 'stn', 'X')).toBe(base);
    expect(addDestination(base, 'TOOLONG', 'X')).toBe(base);
  });
});

describe('renameDestination', () => {
  it('moves the port, its rates, the lock flag and template overrides', () => {
    const start = structuredClone(base);
    start.destinations.AMS = { name: 'AMSTERDAM', haul: 'long' };
    start.rates.iata.AMS = { n: 80 };
    start.rates.editable.AMS = true;
    start.templates['tpl_157']!.rateOverrides = { AMS: { n: 75 } };

    const next = renameDestination(start, 'AMS', 'SPL');
    expect(next.destinations.AMS).toBeUndefined();
    expect(next.destinations.SPL).toEqual({ name: 'AMSTERDAM', haul: 'long' });
    expect(next.rates.iata.SPL).toEqual({ n: 80 });
    expect(next.rates.iata.AMS).toBeUndefined();
    expect(next.rates.editable.SPL).toBe(true);
    expect(next.templates['tpl_157']!.rateOverrides.SPL).toEqual({ n: 75 });
    expect(start.destinations.AMS).toBeDefined();
  });

  it('refuses an existing code or an invalid one', () => {
    expect(renameDestination(base, 'STN', 'LHR')).toBe(base);
    expect(renameDestination(base, 'STN', 'XX')).toBe(base);
  });
});

describe('deleteDestination', () => {
  it('removes the port, its rates and its lock flag', () => {
    const result = deleteDestination(base, 'STN');
    expect(result.blockedBy).toEqual([]);
    expect(result.settings.destinations.STN).toBeUndefined();
    expect(result.settings.rates.iata.STN).toBeUndefined();
  });

  it('is refused while a template still overrides the port', () => {
    const start = structuredClone(base);
    start.templates['tpl_157']!.rateOverrides = { STN: { n: 70 } };
    const result = deleteDestination(start, 'STN');
    expect(result.settings).toBe(start);
    expect(result.blockedBy).toHaveLength(1);
  });
});

describe('pending imports', () => {
  it('builds a stable id', () => {
    expect(pendingId('New York NY', 'US')).toBe('new_york_ny_us');
    expect(pendingId('', '')).toBe('city_xx');
  });

  it('merges new cities and skips duplicates', () => {
    const first = mergePending(base, [
      { name: 'Amsterdam', country: 'NL', rates: { n: 80 } },
      { name: 'Nowhere', country: 'US', rates: {} },
    ]);
    expect(first.added).toBe(1);
    expect(first.settings.rates.pending).toEqual([
      { id: 'amsterdam_nl', name: 'Amsterdam', country: 'NL', rates: { n: 80 } },
    ]);

    const again = mergePending(first.settings, [
      { name: 'Amsterdam', country: 'NL', rates: { n: 81 } },
    ]);
    expect(again.added).toBe(0);
    expect(again.skipped).toBe(1);
    expect(again.settings).toBe(first.settings);
  });

  it('promotes a pending city once a code is typed', () => {
    const merged = mergePending(base, [
      { name: 'Amsterdam', country: 'NL', rates: { min: 300, n: 80 } },
    ]);
    const result = promotePending(merged.settings, 'amsterdam_nl', 'AMS');
    expect(result.error).toBeNull();
    expect(result.settings.destinations.AMS).toEqual({
      name: 'AMSTERDAM',
      haul: 'long',
      country: 'NL',
    });
    expect(result.settings.rates.iata.AMS).toEqual({ min: 300, n: 80 });
    expect(result.settings.rates.editable.AMS).toBe(true);
    expect(result.settings.rates.pending).toEqual([]);
  });

  it('rejects a bad or duplicate code', () => {
    const merged = mergePending(base, [
      { name: 'Amsterdam', country: 'NL', rates: { n: 80 } },
    ]);
    expect(promotePending(merged.settings, 'amsterdam_nl', 'AM').error).toContain('3 個大寫');
    expect(promotePending(merged.settings, 'amsterdam_nl', 'STN').error).toContain('已經存在');
    expect(promotePending(merged.settings, 'missing', 'AMS').error).toContain('找不到');
  });
});
