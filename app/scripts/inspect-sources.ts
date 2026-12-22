import { readFile } from 'node:fs/promises';
import { parseFlightPlan } from '../src/shared/flightPlan';
import { parseListing } from '../src/shared/listing';
import { formatMawb } from '../src/shared/mawbNumber';

/** Developer CLI: parses the two source workbooks and prints a quick summary. */
async function main(): Promise<void> {
  const flightPath = process.argv[2] ?? '../10.19号QR8415HKG-STN航班计划表1 (1).xlsx';
  const listingPath = process.argv[3] ?? '../HC HIN LISTING.xlsx';

  const flight = parseFlightPlan(new Uint8Array(await readFile(flightPath)));
  console.log('flight plan:', flight.sheetName, 'header row', flight.headerRow);
  console.log('columns:', JSON.stringify(flight.columns));
  console.log('rows:', flight.rows.length);
  if (flight.warnings.length) console.log('warnings:', flight.warnings);

  const samples = flight.rows.slice(0, 2);
  for (const row of samples) {
    console.log('---');
    console.log(formatMawb(row.mawb), row.flightNo, row.flightDate, row.destination);
    console.log('pcs/gw/cbm/cw:', row.pieces, row.grossWeight, row.cbm, row.chargeableWeight);
    console.log('shipper:', JSON.stringify(row.shipper));
    console.log('consignee:', JSON.stringify(row.consignee));
    console.log('handling:', JSON.stringify(row.handlingInfo));
    console.log('commodity:', JSON.stringify(row.commodity));
    console.log('notify:', JSON.stringify(row.notify));
  }

  const first = flight.rows[0];
  const listing = parseListing(new Uint8Array(await readFile(listingPath)), {
    flightDate: first?.flightDate,
  });
  console.log('--- listing sheet:', listing.sheetName, 'blocks:', listing.blocks.size);
  if (listing.warnings.length) console.log('warnings:', listing.warnings);

  for (const mawb of ['15769001925', first?.mawb]) {
    if (!mawb) continue;
    const block = listing.blocks.get(mawb);
    console.log(`block ${formatMawb(mawb)}:`, block ? JSON.stringify(block) : 'NOT FOUND');
  }
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
