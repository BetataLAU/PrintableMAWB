import { readFile, writeFile } from 'node:fs/promises';
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';

interface TextItem {
  str: string;
  x: number;
  y: number;
  width: number;
  fontName: string;
}

async function extract(path: string): Promise<TextItem[]> {
  const data = new Uint8Array(await readFile(path));
  const doc = await pdfjs.getDocument({ data, useSystemFonts: true, isEvalSupported: false }).promise;
  const page = await doc.getPage(1);
  const content = await page.getTextContent();
  const items: TextItem[] = [];
  for (const raw of content.items) {
    if (!('str' in raw)) continue;
    const item = raw as { str: string; transform: number[]; width: number; fontName: string };
    if (item.str.trim() === '') continue;
    items.push({
      str: item.str,
      x: Number(item.transform[4]?.toFixed(2) ?? 0),
      y: Number(item.transform[5]?.toFixed(2) ?? 0),
      width: Number(item.width.toFixed(2)),
      fontName: item.fontName,
    });
  }
  await doc.destroy();
  return items;
}

async function main(): Promise<void> {
  const path = process.argv[2];
  if (!path) throw new Error('usage: tsx scripts/extract-text.ts <pdf> [out.json]');
  const items = await extract(path);
  const sorted = items.sort((a, b) => b.y - a.y || a.x - b.x);
  if (process.argv[3]) {
    await writeFile(process.argv[3], JSON.stringify(sorted, null, 2));
    console.log('items:', sorted.length, '->', process.argv[3]);
    return;
  }
  for (const it of sorted) {
    console.log(`y=${it.y.toFixed(2).padStart(7)} x=${it.x.toFixed(2).padStart(7)} w=${it.width.toFixed(2).padStart(6)} ${it.fontName} | ${it.str}`);
  }
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
