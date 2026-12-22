import { describe, expect, it } from 'vitest';
import { seedSettings } from '../src/shared/settings/seed';
import { templatesUsingProfile } from '../src/shared/settings/usage';

const settings = seedSettings('2026-10-25T00:00:00.000Z');

describe('templatesUsingProfile', () => {
  it('lists the templates assigned to the profile, sorted by prefix', () => {
    const usage = templatesUsingProfile(settings, 'cp_223');
    expect(usage.map((template) => template.prefix)).toEqual(['223', '317', '574', '586']);
    expect(usage.every((template) => template.chargeProfile === 'cp_223')).toBe(true);
  });

  it('matches the per-profile count shown in the list', () => {
    for (const id of Object.keys(settings.chargeProfiles)) {
      const count = Object.values(settings.templates).filter(
        (template) => template.chargeProfile === id,
      ).length;
      expect(templatesUsingProfile(settings, id)).toHaveLength(count);
    }
  });

  it('returns nothing without a profile or for an unknown id', () => {
    expect(templatesUsingProfile(settings, null)).toEqual([]);
    expect(templatesUsingProfile(settings, 'cp_missing')).toEqual([]);
  });
});
