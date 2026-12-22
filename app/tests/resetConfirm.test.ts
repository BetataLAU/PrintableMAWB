import { describe, expect, it } from 'vitest';
import { isResetArmed } from '../src/web/settings/ResetConfirmPanel';

describe('isResetArmed', () => {
  it('requires the typed confirmation word', () => {
    expect(isResetArmed('')).toBe(false);
    expect(isResetArmed('還')).toBe(false);
    expect(isResetArmed('RESE')).toBe(false);
    expect(isResetArmed('確定')).toBe(false);
  });

  it('accepts 「還原」 or RESET in any case, ignoring spaces', () => {
    expect(isResetArmed('還原')).toBe(true);
    expect(isResetArmed('  還原  ')).toBe(true);
    expect(isResetArmed('RESET')).toBe(true);
    expect(isResetArmed(' reset ')).toBe(true);
  });
});
