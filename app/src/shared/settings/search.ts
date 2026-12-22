/** Template search used by the settings list and the LOT template picker. */

import type {
  AirlineSettings,
  IssuingCarrierSettings,
  Settings,
  TemplateSettings,
} from './types';

export interface TemplateMatch {
  template: TemplateSettings;
  airline: AirlineSettings | null;
  carrier: IssuingCarrierSettings | null;
  score: number;
}

function haystack(match: Omit<TemplateMatch, 'score'>): string {
  const { template, airline, carrier } = match;
  return [
    template.prefix,
    template.label,
    template.shortName,
    template.alias,
    template.iataCode,
    template.accountNo,
    airline?.code ?? '',
    airline?.name ?? '',
    carrier?.name ?? '',
    carrier?.city ?? '',
  ]
    .join(' ')
    .toLowerCase();
}

function scoreOf(match: Omit<TemplateMatch, 'score'>, query: string): number {
  if (!query) return 0;
  const q = query.toLowerCase();
  const { template, airline, carrier } = match;
  let score = 0;
  if (template.prefix === q) score += 100;
  if (airline?.code && airline.code.toLowerCase() === q) score += 90;
  if (template.prefix.startsWith(q)) score += 40;
  if (template.iataCode.toLowerCase() === q) score += 30;
  if (carrier?.name.toLowerCase().includes(q)) score += 20;
  if (template.label.toLowerCase().includes(q)) score += 10;
  return score;
}

/** Matches every whitespace-separated token; empty query returns all templates. */
export function searchTemplates(
  settings: Settings,
  query: string,
  options: { includeDisabled?: boolean } = {},
): TemplateMatch[] {
  const text = query.trim();
  const tokens = text.toLowerCase().split(/\s+/u).filter(Boolean);
  const items = Object.values(settings.templates)
    .filter((template) => options.includeDisabled || template.enabled)
    .map((template) => ({
      template,
      airline: settings.airlines[template.prefix] ?? null,
      carrier: settings.issuingCarriers[template.issuingCarrier] ?? null,
    }))
    .filter((item) => {
      if (tokens.length === 0) return true;
      const text = haystack(item);
      return tokens.every((token) => text.includes(token));
    })
    .map((item) => ({ ...item, score: scoreOf(item, text) }));

  return items.sort(
    (a, b) =>
      b.score - a.score ||
      (a.template.shortName || a.template.label).localeCompare(b.template.shortName || b.template.label),
  );
}

/** "157(QR)·AGL" when a short name exists, otherwise the full label. */
export function templateTitle(
  template: TemplateSettings,
  airline: AirlineSettings | null,
  carrier: IssuingCarrierSettings | null,
): string {
  if (template.shortName) return template.shortName;
  const code = airline?.code ? `(${airline.code})` : '';
  return `${template.prefix}${code} + ${carrier?.name ?? template.issuingCarrier}`;
}
