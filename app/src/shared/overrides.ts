import type { MawbDisplay } from './types';

export type DisplayPatch = Partial<MawbDisplay>;

/**
 * Applies an edit on top of the stored overrides. Values that match the rule
 * based display are removed instead of being pinned, so future rule changes
 * still reach MAWBs that were only partially edited.
 */
export function applyOverrides(
  defaults: DisplayPatch,
  current: DisplayPatch,
  patch: DisplayPatch,
): DisplayPatch {
  const next: DisplayPatch = { ...current };
  for (const [key, value] of Object.entries(patch) as [keyof MawbDisplay, string][]) {
    if (value === defaults[key]) delete next[key];
    else next[key] = value;
  }
  return next;
}
