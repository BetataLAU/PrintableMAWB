import { existsSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseFlightPlan } from '../src/shared/flightPlan';
import { parseListing } from '../src/shared/listing';

const flightPath = '../10.19号QR8415HKG-STN航班计划表1 (1).xlsx';
const listingPath = '../HC HIN LISTING.xlsx';
const hasSources = existsSync(flightPath) && existsSync(listingPath);

describe.skipIf(!hasSources)('source workbooks', () => {
  it('maps the flight plan columns by header name', () => {
    const result = parseFlightPlan(new Uint8Array(readFileSync(flightPath)));
    expect(result.headerRow).toBe(1);
    expect(result.rows).toHaveLength(37);
    expect(result.columns.mawb).toBe(3);
    expect(result.columns.shipper).toBe(16);
    expect(result.columns.commodity).toBe(21);

    const first = result.rows[0];
    expect(first?.mawb).toBe('15769002242');
    expect(first?.destination).toBe('STN');
    expect(first?.flightNo).toBe('QR8415');
    expect(first?.flightDate).toBe('2026-10-19');
    expect(first?.pieces).toBe(141);
    expect(first?.grossWeight).toBe(2677);
    expect(first?.cbm).toBe(17.1);
    expect(first?.handlingInfo).toContain('TOTAL: (141) PACKAGES ONLY.');
    expect(first?.shipper.startsWith('RICH-SALE')).toBe(true);
  });

  it('aggregates the listing block for a MAWB', () => {
    const result = parseListing(new Uint8Array(readFileSync(listingPath)), {
      flightDate: '2026-10-16',
    });
    expect(result.sheetName).toBe('202610');
    const block = result.blocks.get('15769001925');
    expect(block?.totalWeight).toBe(1710);
    expect(block?.totalPieces).toBe(1);
    expect(block?.firstType).toBe('P');
    expect(block?.lines[0]?.uld).toBe('PMC88203QR');
    expect(block?.lines[0]?.contour).toBe('H3');
    expect(block?.cbm).toBe(12.32);
  });
});
