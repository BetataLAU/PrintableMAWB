import { describe, expect, it } from 'vitest';
import { applyDerive, deriveFromLots, type LotLike } from '../src/shared/settings/derive';
import { searchTemplates } from '../src/shared/settings/search';
import { seedSettings } from '../src/shared/settings/seed';
import { validateSettings } from '../src/shared/settings/validate';
import { focusCaretAtEnd, reassignTemplates, removeRecord } from '../src/web/settings/helpers';

const NOW = '2026-10-22T00:00:00.000Z';
const settings = seedSettings(NOW);

describe('validateSettings', () => {
  it('accepts the factory seed', () => {
    const result = validateSettings(settings);
    expect(result.errors).toEqual([]);
  });

  it('rejects an invalid prefix, destination and rate', () => {
    const broken = structuredClone(settings);
    broken.airlines['XX'] = { ...broken.airlines['157']!, prefix: 'XX' };
    broken.destinations.ste = { name: 'LOWER', haul: 'long' };
    broken.rates.iata.STN = { n: 0 };
    const result = validateSettings(broken);
    expect(result.errors.join(' ')).toContain('prefix 必須是 3 位數字');
    expect(result.errors.join(' ')).toContain('目的站 ste 必須是 3 個大寫字母');
    expect(result.errors.join(' ')).toContain('IATA 費率 STN 的 N 必須大於 0');
  });

  it('rejects invalid rate lock entries', () => {
    const broken = structuredClone(settings);
    broken.rates.editable = { stn: true, STN: 'yes' as unknown as boolean };
    const errors = validateSettings(broken).errors.join(' ');
    expect(errors).toContain('費率鎖定 stn 必須是 3 個大寫字母');
    expect(errors).toContain('費率鎖定 STN 必須是 true/false');
  });

  it('rejects an invalid destination country', () => {
    const broken = structuredClone(settings);
    broken.destinations.STN!.country = 'gb';
    expect(validateSettings(broken).errors.join(' ')).toContain(
      '目的站 STN 國別必須是 0 或 2 個大寫字母',
    );
    const ok = structuredClone(settings);
    ok.destinations.STN!.country = 'GB';
    expect(validateSettings(ok).errors).toEqual([]);
  });

  it('accepts an unlocked port', () => {
    const unlocked = structuredClone(settings);
    unlocked.rates.editable = { STN: true };
    expect(validateSettings(unlocked).errors).toEqual([]);
  });

  it('rejects templates pointing at missing masters', () => {
    const broken = structuredClone(settings);
    broken.templates['tpl_157']!.issuingCarrier = 'ic_missing';
    broken.templates['tpl_157']!.chargeProfile = 'cp_missing';
    const result = validateSettings(broken);
    expect(result.errors.join(' ')).toContain('簽發代理不存在');
    expect(result.errors.join(' ')).toContain('費用組合不存在');
  });

  it('rejects unsupported charge formulas', () => {
    const broken = structuredClone(settings);
    broken.chargeProfiles['cp_157']!.agent = [
      { label: 'X:', formula: { kind: 'unknown' } as never },
      null,
      null,
    ];
    expect(validateSettings(broken).errors.join(' ')).toContain('公式類型不支援');
  });
});

describe('searchTemplates', () => {
  it('finds a template by prefix, airline name, carrier name or IATA code', () => {
    expect(searchTemplates(settings, '157')[0]?.template.id).toBe('tpl_157');
    expect(searchTemplates(settings, 'QATAR')[0]?.template.id).toBe('tpl_157');
    expect(searchTemplates(settings, 'AIR GLOBAL')[0]?.template.prefix).toBe('157');
    expect(searchTemplates(settings, '13-3-0182')[0]?.template.prefix).toBe('157');
  });

  it('requires every whitespace separated token to match', () => {
    expect(searchTemplates(settings, '157 QATAR')).toHaveLength(1);
    expect(searchTemplates(settings, '157 CARGOLUX')).toHaveLength(0);
  });

  it('returns every enabled template for an empty query', () => {
    expect(searchTemplates(settings, '')).toHaveLength(Object.keys(settings.templates).length);
  });
});

describe('carrier deletion helpers', () => {
  it('removes a carrier without mutating the original record', () => {
    const carriers = structuredClone(settings.issuingCarriers);
    const id = 'ic_air_global_ltd_hkg';
    const next = removeRecord(carriers, id);
    expect(next[id]).toBeUndefined();
    expect(carriers[id]).toBeDefined();
  });

  it('moves only the templates that used the deleted carrier', () => {
    const templates = structuredClone(settings.templates);
    const from = 'ic_air_global_ltd_hkg';
    const to = 'ic_air_global_limited_hkg';
    const next = reassignTemplates(templates, from, to);
    expect(Object.values(next).some((template) => template.issuingCarrier === from)).toBe(false);
    expect(next['tpl_233']?.issuingCarrier).toBe(to);
    expect(templates['tpl_233']?.issuingCarrier).toBe(from);
    expect(next['tpl_157']).toBe(templates['tpl_157']);
  });
  it('keeps the settings valid after reassigning and deleting', () => {
    const next = structuredClone(settings);
    const from = 'ic_air_global_ltd_hkg';
    const to = 'ic_air_global_limited_hkg';
    next.templates = reassignTemplates(next.templates, from, to);
    next.issuingCarriers = removeRecord(next.issuingCarriers, from);
    expect(validateSettings(next).errors).toEqual([]);
  });
});

describe('focusCaretAtEnd', () => {
  it('focuses the input and puts the caret after the last character', () => {
    const calls: string[] = [];
    const input = {
      value: '157',
      focus: () => calls.push('focus'),
      setSelectionRange: (start: number, end: number) => calls.push(`caret ${start}-${end}`),
    } as unknown as HTMLInputElement;

    focusCaretAtEnd(input);

    expect(calls).toEqual(['focus', 'caret 3-3']);
  });

  it('does nothing when the row was not rendered', () => {
    expect(() => focusCaretAtEnd(null)).not.toThrow();
  });
});

describe('deriveFromLots', () => {
  const lots: LotLike[] = [
    { id: 'A', rows: [{ mawb: '15769002242', destination: 'STN' }] },
    { id: 'B', rows: [{ mawb: '23369002242', destination: 'STN' }, { mawb: '23369002253', destination: 'LAX' }] },
    { id: 'C', rows: [{ mawb: '99969002242', destination: 'ZZZ' }] },
  ];

  it('reports existing, creatable and unresolvable combinations', () => {
    const result = deriveFromLots(lots, settings);
    const byPrefix = Object.fromEntries(result.templates.map((row) => [row.prefix, row]));
    expect(byPrefix['157']?.action).toBe('exists');
    expect(byPrefix['233']?.action).toBe('exists');
    expect(byPrefix['999']?.action).toBe('unresolved');
    const dest = Object.fromEntries(result.destinations.map((row) => [row.code, row]));
    expect(dest['STN']?.action).toBe('exists');
    expect(dest['ZZZ']?.action).toBe('unresolved');
    expect(byPrefix['233']?.lotIds).toEqual(['B']);
  });

  it('creates the missing seed entries once and never overwrites', () => {
    const empty = structuredClone(settings);
    empty.airlines = {};
    empty.templates = {};
    empty.issuingCarriers = {};
    empty.chargeProfiles = {};
    empty.destinations = {};
    empty.rates.iata = {};

    const result = deriveFromLots(lots, empty);
    const first = applyDerive(empty, result);
    expect(Object.keys(first.settings.airlines).sort()).toEqual(['157', '233']);
    expect(Object.keys(first.settings.templates).sort()).toEqual(['tpl_157', 'tpl_233']);
    expect(first.created.destinations.sort()).toEqual(['LAX', 'STN']);
    expect(first.settings.rates.iata.STN).toEqual({ n: 66.74 });

    const second = applyDerive(first.settings, deriveFromLots(lots, first.settings));
    expect(second.created.templates).toEqual([]);
    expect(second.created.airlines).toEqual([]);
  });
});
