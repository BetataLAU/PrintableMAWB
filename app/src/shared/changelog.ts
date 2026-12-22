/** Minimal parser for CHANGELOG.md: `## title` starts an entry, `- item` adds a bullet. */

export interface ChangelogEntry {
  title: string;
  items: string[];
}

export function parseChangelog(markdown: string): ChangelogEntry[] {
  const entries: ChangelogEntry[] = [];
  let current: ChangelogEntry | null = null;

  for (const raw of markdown.split(/\r?\n/u)) {
    const line = raw.trim();
    if (!line) continue;
    if (line.startsWith('## ')) {
      current = { title: line.slice(3).trim(), items: [] };
      entries.push(current);
      continue;
    }
    if (line.startsWith('# ') || !current) continue;
    const item = line.replace(/^[-*]\s+/u, '').trim();
    if (item) current.items.push(item);
  }

  return entries;
}
