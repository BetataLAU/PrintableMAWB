import { existsSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { compareSample } from '../scripts/compare-sample';
import { sampleListing, sampleRow } from '../scripts/fixtures/sampleMawb';
import { buildDisplay, buildMawb } from '../src/shared/buildMawb';
import { renderMawbPdf } from '../src/shared/pdf/render';

const referencePath = '../Outcome Sample/157-69001925+001.pdf';
const hasReference = existsSync(referencePath);

describe.skipIf(!hasReference)('PDF regression against the 157 sample', () => {
  it('keeps the golden size, overflow-free output and all 75 stamped positions', async () => {
    const document = buildMawb(sampleRow, sampleListing, { today: '2026-10-16' });
    const base = new Uint8Array(readFileSync('assets/bases/CNEE_ORANGE.pdf'));
    const { bytes, overflow } = await renderMawbPdf(base, buildDisplay(document));

    expect(overflow).toEqual([]);
    expect(bytes.length).toBeGreaterThan(10 * 1024);
    expect(bytes.length).toBeLessThan(15 * 1024);

    const comparison = await compareSample(referencePath, bytes);
    expect(comparison.referenceRuns).toBe(75);
    expect(comparison.missing).toEqual([]);
    expect(comparison.shifted).toEqual([]);
  }, 20000);
});
