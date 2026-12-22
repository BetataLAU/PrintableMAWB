/** Small immutable helpers used by the settings editors. */

import type { Settings, TemplateSettings } from '../../shared/settings/types';

export function patchRecord<T>(
  record: Record<string, T>,
  id: string,
  patch: Partial<T>,
): Record<string, T> {
  const current = record[id];
  if (!current) return record;
  return { ...record, [id]: { ...current, ...patch } };
}

export function removeRecord<T>(record: Record<string, T>, id: string): Record<string, T> {
  const next = { ...record };
  delete next[id];
  return next;
}

/** Moves every template that points at `fromId` to `toId` (leaves other fields untouched). */
export function reassignTemplates(
  templates: Record<string, TemplateSettings>,
  fromId: string,
  toId: string,
): Record<string, TemplateSettings> {
  const next: Record<string, TemplateSettings> = {};
  for (const [id, template] of Object.entries(templates)) {
    next[id] =
      template.issuingCarrier === fromId ? { ...template, issuingCarrier: toId } : template;
  }
  return next;
}

/**
 * Deletes one template and clears the airline `defaultTemplate` that pointed at
 * it, so 「航空公司」 never keeps a dangling id. Returns a new settings object.
 */
export function removeTemplate(settings: Settings, templateId: string): Settings {
  const airlines: Settings['airlines'] = {};
  for (const [prefix, airline] of Object.entries(settings.airlines)) {
    airlines[prefix] =
      airline.defaultTemplate === templateId ? { ...airline, defaultTemplate: '' } : airline;
  }
  return {
    ...settings,
    templates: removeRecord(settings.templates, templateId),
    airlines,
  };
}

/** Confirmation text shown before a template is deleted (lists the side effects). */
export function templateDeleteWarning(settings: Settings, template: TemplateSettings): string {
  const siblings = Object.values(settings.templates).filter(
    (item) => item.id !== template.id && item.prefix === template.prefix,
  );
  const lines = [
    `確定刪除模板「${template.label}」？`,
    siblings.length === 0
      ? `航空公司 ${template.prefix} 刪除後沒有模板，要重新建立才能打單。`
      : `航空公司 ${template.prefix} 還有 ${siblings.length} 個模板，重新產生 MAWB 會改用其他模板。`,
  ];
  const airline = settings.airlines[template.prefix];
  if (airline?.defaultTemplate === template.id) {
    lines.push(`「${airline.name}」的預設模板會一併清除。`);
  }
  lines.push('已經產生的版本與 PDF 不受影響。');
  return lines.join('\n');
}

/** Name used for ordering: the trimmed label, falling back to the id when blank. */
function sortName<T extends { label?: string }>(record: Record<string, T>, id: string): string {
  return record[id]?.label?.trim() || id;
}

/** Name first, id as tie-breaker, so two identical labels still have a fixed order. */
function compareByName<T extends { label?: string }>(
  record: Record<string, T>,
  a: string,
  b: string,
): number {
  return sortName(record, a).localeCompare(sortName(record, b)) || a.localeCompare(b);
}

/**
 * Ids of a labeled record ordered by name (label), falling back to the id when
 * two labels tie or a label is blank. `keep` lists ids whose current position
 * must be respected first — so an unsaved rename does not reshuffle the list —
 * and every other id follows in name order (an unknown id lands at the bottom).
 */
export function idsSortedByName<T extends { label?: string }>(
  record: Record<string, T>,
  keep: readonly string[] = [],
): string[] {
  const byName = Object.keys(record).sort((a, b) => compareByName(record, a, b));
  const kept = keep.filter((id) => id in record);
  const keptIds = new Set(kept);
  return [...kept, ...byName.filter((id) => !keptIds.has(id))];
}

/**
 * Puts a freshly added id into the current list `order` at the position its name
 * dictates, so 「新增組合」 shows up in place instead of at the bottom. Every other
 * id keeps its position — an unsaved rename does not reshuffle the rest of the list.
 */
export function insertByName<T extends { label?: string }>(
  order: readonly string[],
  record: Record<string, T>,
  id: string,
): string[] {
  const next = order.filter((other) => other !== id && other in record);
  const at = next.findIndex((other) => compareByName(record, id, other) < 0);
  next.splice(at === -1 ? next.length : at, 0, id);
  return next;
}

/** Ensures an id is unique inside a record (e.g. tpl_157 → tpl_157_2). */
export function uniqueId(base: string, existing: Record<string, unknown>): string {
  if (!existing[base]) return base;
  let index = 2;
  while (existing[`${base}_${index}`]) index += 1;
  return `${base}_${index}`;
}

/**
 * Focuses an input and puts the caret after the last character, so Backspace
 * clears the prefilled value from the right (used by "新增價格列").
 */
export function focusCaretAtEnd(input: HTMLInputElement | null | undefined): void {
  if (!input) return;
  input.focus();
  const end = input.value.length;
  input.setSelectionRange(end, end);
}

/** "AIR GLOBAL LIMITED / HKG" -> "ic_air_global_limited_hkg" (same as the server seed). */
export function slugId(prefix: string, value: string): string {
  const slug =
    String(value ?? '')
      .toLowerCase()
      .replace(/[^a-z0-9]+/gu, '_')
      .replace(/^_+|_+$/gu, '') || 'item';
  return `${prefix}_${slug}`;
}

/** "157(QR) + AIR GLOBAL LIMITED / HKG" */
export function templateLabel(prefix: string, code: string, carrierName: string): string {
  return `${prefix}${code ? `(${code})` : ''} + ${carrierName}`;
}
