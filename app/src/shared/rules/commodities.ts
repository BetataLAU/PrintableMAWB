/**
 * Legacy VBA commodity lookup for bare keywords (adds HS codes / battery lines).
 *
 * Not used by `buildMawb` at the moment: the flight plan already carries the
 * finished wording and the user asked to print the commodity column verbatim.
 * Kept for a future re-enable; call `buildCommodity` explicitly if needed.
 */

interface CommodityRule {
  text: string;
  battery?: 'PI967' | 'PI970';
}

const RULES: Record<string, CommodityRule> = {
  'CONSOLIDATION SHIPMENT AS PER ATTACHED CARGO MANIFEST': { text: 'CONSOL SHPT' },
  CLOTHES: { text: 'CLOTHES(T-SHIRT/DRESS)-HS:610332' },
  CROCHET: { text: 'CROCHET -HS:392690' },
  SHOE: { text: 'SHOE -HS:640291' },
  HAIRPIN: { text: 'HAIRPIN -HS:961519' },
  'KEY CHAIN': { text: 'KEY CHAIN -HS:830810' },
  'LAUNDRY DETERGENT': { text: 'LAUNDRY DETERGENT (SUPER OIL DETERGENT) -HS:340250\n-NOT RESTRICTED' },
  CAMERA: { text: 'CAMERA -HS:852589', battery: 'PI967' },
  HEADLAMP: { text: 'HEADLAMP -HS:851220', battery: 'PI967' },
  LAPTOP: { text: 'LAPTOP -HS:847130', battery: 'PI967' },
  'LED LIGHT': { text: 'LED LIGHT -HS:940542', battery: 'PI967' },
  'MINI PC': { text: 'MINI PC -HS:847130', battery: 'PI967' },
  MASSAGER: { text: 'MASSAGER -HS:901910', battery: 'PI967' },
  'NETWORK ATTACHED STORAGE': { text: 'NETWORK ATTACHED STORAGE -HS:847330', battery: 'PI970' },
  SMARTWATCH: { text: 'SMARTWATCH -HS:851762', battery: 'PI967' },
  'TABLE LAMP': { text: 'TABLE LAMP -HS:940511', battery: 'PI967' },
  'TABLET PC': { text: 'TABLET PC -HS:847130', battery: 'PI967' },
};

const LEADING_PHRASE = /^\s*([\w]+(?:\s+[\w]+)*)/u;

function batteryLine(kind: 'PI967' | 'PI970', pieces: number): string {
  const chemistry = kind === 'PI970' ? 'LITHIUM METAL' : 'LITHIUM ION';
  return `${chemistry} BATTERIES IN COMPLIANCE WITH SECTION II OF ${kind} -${pieces} PKGS`;
}

function ruleFor(line: string): CommodityRule | null {
  const phrase = LEADING_PHRASE.exec(line)?.[1]?.toUpperCase().replace(/\s+/gu, ' ').trim();
  if (!phrase) return null;
  return RULES[phrase] ?? null;
}

/**
 * The current flight plan already carries HS codes in the commodity column;
 * only bare keywords (the old template) go through the lookup table.
 */
export function buildCommodity(raw: string, pieces: number): string {
  const source = raw.trim();
  if (!source) return '';
  if (/HS\s*[:：]?/iu.test(source)) return source;

  const mapped = source
    .split('\n')
    .map((line) => {
      const rule = ruleFor(line);
      if (!rule) return line.trim();
      return rule.battery ? `${rule.text}\n${batteryLine(rule.battery, pieces)}` : rule.text;
    })
    .filter((line) => line.length > 0)
    .join('\n');

  return mapped || source;
}
