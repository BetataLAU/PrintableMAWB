import { readFile } from 'node:fs/promises';
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';

interface Item {
  str: string;
  x: number;
  y: number;
  fontName: string;
}

async function extract(path: string): Promise<Item[]> {
  const data = new Uint8Array(await readFile(path));
  const doc = await pdfjs.getDocument({ data, isEvalSupported: false }).promise;
  const page = await doc.getPage(1);
  const content = await page.getTextContent();
  const items: Item[] = [];
  for (const raw of content.items) {
    if (!('str' in raw)) continue;
    const item = raw as { str: string; transform: number[]; fontName: string };
    const text = item.str.trim();
    if (!text) continue;
    items.push({
      str: text,
      x: Number((item.transform[4] ?? 0).toFixed(3)),
      y: Number((item.transform[5] ?? 0).toFixed(3)),
      fontName: item.fontName,
    });
  }
  await doc.destroy();
  return items;
}

interface Fit {
  scale: number;
  offset: number;
  matches: number;
  maxResidual: number;
}

function fit(pairs: { base: number; ref: number }[]): Fit {
  const n = pairs.length;
  const meanBase = pairs.reduce((sum, p) => sum + p.base, 0) / n;
  const meanRef = pairs.reduce((sum, p) => sum + p.ref, 0) / n;
  let cov = 0;
  let variance = 0;
  for (const pair of pairs) {
    cov += (pair.ref - meanRef) * (pair.base - meanBase);
    variance += (pair.ref - meanRef) ** 2;
  }
  const scale = cov / variance;
  const offset = meanBase - scale * meanRef;
  const maxResidual = Math.max(
    ...pairs.map((pair) => Math.abs(scale * pair.ref + offset - pair.base)),
  );
  return { scale, offset, matches: n, maxResidual };
}

async function main(): Promise<void> {
  const [basePath, refPath] = process.argv.slice(2);
  if (!basePath || !refPath) throw new Error('usage: calibrate.ts <base.pdf> <reference.pdf>');

  const base = await extract(basePath);
  const reference = await extract(refPath);
  const baseFont = reference.find((item) => item.str === "Shipper’s Name and Address")?.fontName;
  if (!baseFont) throw new Error('cannot identify the base font in the reference');

  const baseItems = base.filter((item) => item.str.length > 3);
  const refItems = reference.filter((item) => item.fontName === baseFont && item.str.length > 3);

  const pairsY: { base: number; ref: number }[] = [];
  const pairsX: { base: number; ref: number }[] = [];
  const used = new Set<string>();

  for (const refItem of refItems) {
    if (used.has(refItem.str)) continue;
    const baseMatches = baseItems.filter((item) => item.str === refItem.str);
    const refMatches = refItems.filter((item) => item.str === refItem.str);
    if (baseMatches.length !== 1 || refMatches.length !== 1) continue;
    const baseItem = baseMatches[0];
    if (!baseItem) continue;
    used.add(refItem.str);
    pairsY.push({ base: baseItem.y, ref: refItem.y });
    pairsX.push({ base: baseItem.x, ref: refItem.x });
  }

  const fitY = fit(pairsY);
  const fitX = fit(pairsX);
  console.log('matched labels:', pairsY.length);
  console.log(
    `ref -> base  y = ${fitY.scale.toFixed(6)} * refY + ${fitY.offset.toFixed(4)}  (max residual ${fitY.maxResidual.toFixed(3)}pt)`,
  );
  console.log(
    `ref -> base  x = ${fitX.scale.toFixed(6)} * refX + ${fitX.offset.toFixed(4)}  (max residual ${fitX.maxResidual.toFixed(3)}pt)`,
  );
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
