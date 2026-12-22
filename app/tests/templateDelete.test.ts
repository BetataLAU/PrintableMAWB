import { describe, expect, it } from 'vitest';
import { seedSettings } from '../src/shared/settings/seed';
import { validateSettings } from '../src/shared/settings/validate';
import { removeTemplate, templateDeleteWarning } from '../src/web/settings/helpers';

const NOW = '2026-10-22T00:00:00.000Z';
const settings = seedSettings(NOW);

describe('removeTemplate', () => {
  it('removes the template and clears the airline default that pointed at it', () => {
    const next = removeTemplate(settings, 'tpl_157');
    expect(next.templates['tpl_157']).toBeUndefined();
    expect(next.airlines['157']?.defaultTemplate).toBe('');
    // The draft helpers never mutate the settings they receive.
    expect(settings.templates['tpl_157']).toBeDefined();
    expect(settings.airlines['157']?.defaultTemplate).toBe('tpl_157');
  });

  it('keeps every other template and airline untouched', () => {
    const next = removeTemplate(settings, 'tpl_157');
    expect(Object.keys(next.templates)).toHaveLength(Object.keys(settings.templates).length - 1);
    expect(next.templates['tpl_233']).toBe(settings.templates['tpl_233']);
    expect(next.airlines['233']).toBe(settings.airlines['233']);
  });

  it('keeps the settings valid after the template is deleted', () => {
    expect(validateSettings(removeTemplate(settings, 'tpl_157')).errors).toEqual([]);
  });

  it('ignores an unknown template id', () => {
    const next = removeTemplate(settings, 'tpl_missing');
    expect(next.templates).toEqual(settings.templates);
    expect(next.airlines).toEqual(settings.airlines);
  });
});

describe('templateDeleteWarning', () => {
  /** A copy of the seed with a second (non-default) template for 157. */
  const withSibling = (): ReturnType<typeof seedSettings> => {
    const next = structuredClone(settings);
    next.templates['tpl_157_copy'] = {
      ...next.templates['tpl_157']!,
      id: 'tpl_157_copy',
      label: '157(QR) 第二個模板',
    };
    return next;
  };

  it('warns that the airline is left without a template and loses its default', () => {
    const template = settings.templates['tpl_157']!;
    const warning = templateDeleteWarning(settings, template);
    expect(warning).toContain(`確定刪除模板「${template.label}」？`);
    expect(warning).toContain('航空公司 157 刪除後沒有模板');
    expect(warning).toContain('的預設模板會一併清除');
  });

  it('lists the remaining templates when the airline keeps siblings', () => {
    const data = withSibling();
    const warning = templateDeleteWarning(data, data.templates['tpl_157_copy']!);
    expect(warning).toContain('還有 1 個模板');
    expect(warning).not.toContain('的預設模板會一併清除');
  });
});
