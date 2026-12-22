import { readFile } from 'node:fs/promises';
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import { REF_TO_BASE } from '../src/shared/pdf/layout';

interface TextItem {
  str: string;
  x: number;
  y: number;
  fontName: string;
}

export interface ShiftedRun {
  text: string;
  expectedX: number;
  expectedY: number;
  x: number;
  y: number;
}

export interface SampleComparison {
  referenceRuns: number;
  missing: string[];
  shifted: ShiftedRun[];
}

async function extract(data: Uint8Array): Promise<TextItem[]> {
  const document = await pdfjs.getDocument({
    data,
    useSystemFonts: true,
    isEvalSupported: false,
  }).promise;
  const page = await document.getPage(1);
  const content = await page.getTextContent();
  const items: TextItem[] = [];
  for (const raw of content.items) {
    if (!('str' in raw)) continue;
    const item = raw as { str: string; transform: number[]; fontName: string };
    const text = item.str.trim();
    if (!text) continue;
    items.push({
      str: text,
      x: Number((item.transform[4] ?? 0).toFixed(2)),
      y: Number((item.transform[5] ?? 0).toFixed(2)),
      fontName: item.fontName,
    });
  }
  await document.destroy();
  return items;
}

const toBaseX = (x: number): number => x * REF_TO_BASE.scaleX + REF_TO_BASE.offsetX;
const toBaseY = (y: number): number => y * REF_TO_BASE.scaleY + REF_TO_BASE.offsetY;

/**
 * Compares every text run stamped in the reference sample with our rendering.
 * The sample artwork was scaled by iLovePDF, so coordinates are mapped through
 * REF_TO_BASE before comparing.
 */
export async function compareSample(
  referencePath: string,
  oursBytes: Uint8Array,
): Promise<SampleComparison> {
  const reference = await extract(new Uint8Array(await readFile(referencePath)));
  const ours = await extract(new Uint8Array(oursBytes));

  const stampFont = reference.find((item) => item.str === '157' && item.y > 750)?.fontName;
  if (!stampFont) throw new Error('cannot identify the stamped font in the reference PDF');

  const stamped = reference.filter((item) => item.fontName === stampFont);
  const missing: string[] = [];
  const shifted: ShiftedRun[] = [];

  for (const item of stamped) {
    const expectedX = toBaseX(item.x);
    const expectedY = toBaseY(item.y);
    const candidates = ours.filter((candidate) => candidate.str === item.str);
    if (candidates.length === 0) {
      missing.push(item.str);
      continue;
    }
    const best = candidates.reduce((a, b) =>
      Math.hypot(a.x - expectedX, a.y - expectedY) <=
      Math.hypot(b.x - expectedX, b.y - expectedY)
        ? a
        : b,
    );
    if (Math.abs(best.x - expectedX) > 1.5 || Math.abs(best.y - expectedY) > 1.5) {
      shifted.push({
        text: item.str,
        expectedX,
        expectedY,
        x: best.x,
        y: best.y,
      });
    }
  }

  return { referenceRuns: stamped.length, missing, shifted };
}
