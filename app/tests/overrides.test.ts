import { describe, expect, it } from 'vitest';
import { applyOverrides } from '../src/shared/overrides';

const defaults = { shipper: 'DEFAULT', consignee: 'CNEE', pieces: '1' };

describe('applyOverrides', () => {
  it('stores only the fields that differ from the rule output', () => {
    expect(
      applyOverrides(defaults, {}, { shipper: 'DEFAULT', consignee: 'NEW CNEE' }),
    ).toEqual({ consignee: 'NEW CNEE' });
  });

  it('removes an override when the value is set back to the default', () => {
    expect(applyOverrides(defaults, { consignee: 'NEW CNEE' }, { consignee: 'CNEE' })).toEqual({});
  });

  it('keeps overrides that were not part of the patch', () => {
    expect(applyOverrides(defaults, { pieces: '9' }, { shipper: 'DEFAULT' })).toEqual({
      pieces: '9',
    });
  });
});
