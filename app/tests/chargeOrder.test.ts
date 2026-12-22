import { describe, expect, it } from 'vitest';
import { idsSortedByName, insertByName } from '../src/web/settings/helpers';

/** Minimal stand-in for the charge-profile record the 其他費用 list renders. */
const profiles = (rows: [id: string, label: string][]): Record<string, { label: string }> =>
  Object.fromEntries(rows.map(([id, label]) => [id, { label }]));

describe('idsSortedByName', () => {
  it('sorts by name instead of id, so a new profile finds its place', () => {
    const record = profiles([
      ['cp_new', 'ZULU'],
      ['cp_a', 'ALPHA'],
    ]);
    expect(idsSortedByName(record)).toEqual(['cp_a', 'cp_new']);
  });

  it('breaks a label tie with the id', () => {
    const record = profiles([
      ['cp_b', 'SAME'],
      ['cp_a', 'SAME'],
    ]);
    expect(idsSortedByName(record)).toEqual(['cp_a', 'cp_b']);
  });

  it('falls back to the id when the label is blank', () => {
    const record = profiles([
      ['cp_b', '   '],
      ['cp_a', 'ALPHA'],
    ]);
    expect(idsSortedByName(record)).toEqual(['cp_a', 'cp_b']);
  });

  it('keeps the given order and appends every other id by name', () => {
    const record = profiles([
      ['cp_a', 'ALPHA'],
      ['cp_b', 'BRAVO'],
      ['cp_new', 'CHARLIE'],
    ]);
    expect(idsSortedByName(record, ['cp_b', 'cp_a'])).toEqual(['cp_b', 'cp_a', 'cp_new']);
  });

  it('drops kept ids that no longer exist (deleted profile)', () => {
    const record = profiles([['cp_a', 'ALPHA']]);
    expect(idsSortedByName(record, ['cp_gone', 'cp_a'])).toEqual(['cp_a']);
  });

  it('does not mutate the record it receives', () => {
    const record = profiles([
      ['cp_b', 'BRAVO'],
      ['cp_a', 'ALPHA'],
    ]);
    idsSortedByName(record);
    expect(Object.keys(record)).toEqual(['cp_b', 'cp_a']);
  });
});

describe('insertByName', () => {
  it('inserts a new profile between its name neighbours (新增組合 right away)', () => {
    const record = profiles([
      ['cp_a', 'ALPHA'],
      ['cp_c', 'CHARLIE'],
      ['cp_new', 'BRAVO'],
    ]);
    expect(insertByName(['cp_a', 'cp_c'], record, 'cp_new')).toEqual(['cp_a', 'cp_new', 'cp_c']);
  });

  it('appends the new profile when its name sorts last', () => {
    const record = profiles([
      ['cp_a', 'ALPHA'],
      ['cp_new', 'ZULU'],
    ]);
    expect(insertByName(['cp_a'], record, 'cp_new')).toEqual(['cp_a', 'cp_new']);
  });

  it('prepends the new profile when its name sorts first', () => {
    const record = profiles([
      ['cp_a', 'ALPHA'],
      ['cp_new', 'AAA'],
    ]);
    expect(insertByName(['cp_a'], record, 'cp_new')).toEqual(['cp_new', 'cp_a']);
  });

  it('keeps the existing order of the other ids (unsaved rename does not reshuffle)', () => {
    const record = profiles([
      ['cp_z', 'ZULU'],
      ['cp_a', 'ALPHA'],
      ['cp_new', 'MIKE'],
    ]);
    expect(insertByName(['cp_z', 'cp_a'], record, 'cp_new')).toEqual(['cp_new', 'cp_z', 'cp_a']);
  });

  it('drops ids that no longer exist and re-places an id that is already listed', () => {
    const record = profiles([
      ['cp_a', 'ALPHA'],
      ['cp_b', 'BRAVO'],
    ]);
    expect(insertByName(['cp_gone', 'cp_b', 'cp_a'], record, 'cp_a')).toEqual(['cp_a', 'cp_b']);
  });

  it('matches idsSortedByName when the list is already in name order', () => {
    const record = profiles([
      ['cp_a', 'ALPHA'],
      ['cp_b', 'BRAVO'],
      ['cp_new', '新費用組合'],
    ]);
    expect(insertByName(['cp_a', 'cp_b'], record, 'cp_new')).toEqual(idsSortedByName(record));
  });

  it('does not mutate the order it receives', () => {
    const record = profiles([
      ['cp_a', 'ALPHA'],
      ['cp_new', 'AAA'],
    ]);
    const order = ['cp_a'];
    insertByName(order, record, 'cp_new');
    expect(order).toEqual(['cp_a']);
  });
});
