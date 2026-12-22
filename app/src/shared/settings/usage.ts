/** Lookups shared by the settings editors (e.g. which templates use a profile). */

import type { Settings, TemplateSettings } from './types';

/**
 * Templates that use one charge profile, sorted by prefix then label.
 * `null` (nothing selected) and unknown ids return an empty list.
 */
export function templatesUsingProfile(
  settings: Settings,
  profileId: string | null,
): TemplateSettings[] {
  if (!profileId) return [];
  return Object.values(settings.templates)
    .filter((template) => template.chargeProfile === profileId)
    .sort((a, b) => a.prefix.localeCompare(b.prefix) || a.label.localeCompare(b.label));
}
