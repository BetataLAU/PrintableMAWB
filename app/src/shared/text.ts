/** Text helpers ported from the VBA macro plus WinAnsi sanitising for the PDF. */

export function normalizeNewlines(value: string): string {
  return value.replace(/\r\n?/g, '\n');
}

function trimLine(line: string): string {
  return line.replace(/[ \t]+$/u, '').replace(/^[ \t]+/u, '');
}

/** Keeps the first line break, turns the rest into spaces, collapses blanks. */
export function cleanPartyText(raw: string | null | undefined): string {
  const source = normalizeNewlines(String(raw ?? ''));
  let result = '';
  let lineBreaks = 0;
  let previous = '';

  for (const character of source) {
    let current = character;
    if (current === '\n') {
      lineBreaks += 1;
      if (lineBreaks > 1) current = ' ';
    }
    if (previous === ' ' && current === ',') result = result.slice(0, -1);
    if (!(current === ' ' && previous === ' ')) result += current;
    previous = current;
  }

  return result
    .split('\n')
    .map(trimLine)
    .filter((line) => line.length > 0)
    .join('\n');
}

/** Trims every line but keeps the paragraph structure (handling info, commodity). */
export function cleanBlockText(raw: string | null | undefined): string {
  return normalizeNewlines(String(raw ?? ''))
    .split('\n')
    .map(trimLine)
    .filter((line) => line.length > 0)
    .join('\n');
}

const REPLACEMENTS: Record<string, string> = {
  '\u2018': "'",
  '\u2019': "'",
  '\u201C': '"',
  '\u201D': '"',
  '\u2013': '-',
  '\u2014': '-',
  '\u2026': '...',
  '\u00A0': ' ',
  '：': ':',
  '\t': ' ',
};

function isWinAnsiCode(code: number): boolean {
  return code === 10 || (code >= 32 && code <= 126) || (code >= 160 && code <= 255);
}

/** Converts text to the subset of WinAnsi accepted by the standard Helvetica font. */
export function toWinAnsi(value: string): string {
  let output = '';
  for (const character of value) {
    const mapped = REPLACEMENTS[character] ?? character;
    for (const candidate of mapped) {
      output += isWinAnsiCode(candidate.codePointAt(0) ?? 0) ? candidate : '?';
    }
  }
  return output;
}

/**
 * Characters that would be printed as "?" because Helvetica cannot encode them.
 * Typographic punctuation listed in REPLACEMENTS is converted, not reported.
 */
export function findUnsupportedCharacters(value: string): string[] {
  const found = new Set<string>();
  for (const character of value) {
    if (REPLACEMENTS[character]) continue;
    if (!isWinAnsiCode(character.codePointAt(0) ?? 0)) found.add(character);
  }
  return [...found];
}

export function hasNonWinAnsi(value: string): boolean {
  return toWinAnsi(value) !== value;
}
