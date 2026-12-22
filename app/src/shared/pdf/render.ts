import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import { toWinAnsi } from '../text';
import type { MawbDisplay } from '../types';
import { ALL_FIELDS, type FieldSpec } from './layout';

export interface RenderResult {
  bytes: Uint8Array;
  /** Field keys whose text did not fit into the configured box. */
  overflow: string[];
}

/**
 * Bump when the drawing/encoding behaviour changes (font handling, WinAnsi
 * replacements, wrapping): the stored hash includes it so existing revisions
 * are regenerated instead of being reported as "unchanged".
 */
export const RENDER_VERSION = 2;

type Measure = (text: string) => number;

/** Word wrapping with hard breaks for words wider than the box (Excel behaviour). */
export function wrapText(text: string, maxWidth: number, measure: Measure): string[] {
  const lines: string[] = [];
  for (const paragraph of text.split('\n')) {
    const words = paragraph.split(/\s+/u).filter(Boolean);
    if (words.length === 0) {
      lines.push('');
      continue;
    }
    let current = '';
    for (const word of words) {
      const candidate = current ? `${current} ${word}` : word;
      if (measure(candidate) <= maxWidth) {
        current = candidate;
        continue;
      }
      if (current) lines.push(current);
      current = '';
      if (measure(word) <= maxWidth) {
        current = word;
        continue;
      }
      let chunk = '';
      for (const character of word) {
        if (chunk && measure(chunk + character) > maxWidth) {
          lines.push(chunk);
          chunk = character;
        } else {
          chunk += character;
        }
      }
      current = chunk;
    }
    if (current) lines.push(current);
  }
  return lines;
}

function resolveX(field: FieldSpec, width: number): number {
  if (field.align === 'center') return (field.center ?? 0) - width / 2;
  if (field.align === 'right') return (field.right ?? 0) - width;
  return field.x ?? 0;
}

/**
 * Draws the MAWB text on top of the supplied base PDF.
 * The base document is modified in place so the Illustrator layer survives.
 */
export async function renderMawbPdf(
  baseBytes: Uint8Array,
  display: MawbDisplay,
): Promise<RenderResult> {
  const document = await PDFDocument.load(baseBytes, { updateMetadata: false });
  const page = document.getPages()[0];
  if (!page) throw new Error('底圖 PDF 沒有任何頁面');

  const font = await document.embedFont(StandardFonts.Helvetica);
  const overflow: string[] = [];

  for (const field of ALL_FIELDS) {
    const value = toWinAnsi(display[field.key] ?? '');
    if (!value.trim()) continue;

    const measure = (text: string): number => font.widthOfTextAtSize(text, field.size);
    const lines = wrapText(value, field.maxWidth, measure);
    if (lines.length > field.maxLines) overflow.push(field.key);

    lines.slice(0, field.maxLines).forEach((line, index) => {
      if (!line) return;
      page.drawText(line, {
        x: resolveX(field, measure(line)),
        y: field.y - index * field.leading,
        size: field.size,
        font,
        color: rgb(0, 0, 0),
      });
    });
  }

  const bytes = await document.save({ useObjectStreams: true });
  return { bytes, overflow };
}
