import { describe, expect, it } from 'vitest';
import { parseChangelog } from '../src/shared/changelog';

const markdown = [
  '# 更新紀錄',
  '',
  '> 這個檔案會顯示在網站的更新紀錄視窗。',
  '',
  '## 2026-10-18 · 更新紀錄頁',
  '- 新增更新紀錄視窗',
  '- 有新內容時顯示小紅點',
  '',
  '## 2026-10-17 · 第一版',
  '* 上傳航班表與 LISTING',
].join('\n');

describe('parseChangelog', () => {
  it('keeps entries in file order with their bullet items', () => {
    const entries = parseChangelog(markdown);
    expect(entries).toHaveLength(2);
    expect(entries[0]).toEqual({
      title: '2026-10-18 · 更新紀錄頁',
      items: ['新增更新紀錄視窗', '有新內容時顯示小紅點'],
    });
    expect(entries[1]).toEqual({
      title: '2026-10-17 · 第一版',
      items: ['上傳航班表與 LISTING'],
    });
  });

  it('ignores the title and text before the first entry', () => {
    expect(parseChangelog('# 更新紀錄\n\n簡介\n\n')).toEqual([]);
  });

  it('returns an empty list for missing content', () => {
    expect(parseChangelog('')).toEqual([]);
  });
});
