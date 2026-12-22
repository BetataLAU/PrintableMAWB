/** Reads TACT rate-book PDFs (IATA "EXPORT FROM HONG KONG TO ..."). */

import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import {
  mergeTactCities,
  parseTactPages,
  type TactCityRow,
  type TactTextItem,
} from '../shared/tact/parse';

/**
 * Parses one TACT PDF into cities with their general (carrier-less) rates.
 * Unreadable pages are skipped; an empty result means the file is not a rate book.
 */
export async function parseTactPdf(bytes: Uint8Array): Promise<TactCityRow[]> {
  const doc = await pdfjs.getDocument({
    data: bytes,
    useSystemFonts: true,
    isEvalSupported: false,
  }).promise;
  try {
    const pages: TactTextItem[][] = [];
    for (let index = 1; index <= doc.numPages; index += 1) {
      const page = await doc.getPage(index);
      const content = await page.getTextContent();
      const items: TactTextItem[] = [];
      for (const raw of content.items) {
        if (!('str' in raw)) continue;
        const item = raw as { str: string; transform: number[] };
        if (item.str.trim() === '') continue;
        items.push({ x: item.transform[4] ?? 0, y: item.transform[5] ?? 0, str: item.str });
      }
      pages.push(items);
    }
    return mergeTactCities(parseTactPages(pages));
  } finally {
    await doc.destroy();
  }
}
