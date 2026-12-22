import { readFile, writeFile } from 'node:fs/promises';
import { buildDisplay, buildMawb } from '../src/shared/buildMawb';
import { renderMawbPdf } from '../src/shared/pdf/render';
import { compareSample } from './compare-sample';
import { sampleListing, sampleRow } from './fixtures/sampleMawb';

async function main(): Promise<void> {
  const document = buildMawb(sampleRow, sampleListing);
  const display = buildDisplay(document);
  const base = await readFile('assets/bases/CNEE_ORANGE.pdf');
  const { bytes, overflow } = await renderMawbPdf(base, display);
  await writeFile('/tmp/ours.pdf', bytes);

  console.log('--- generated ---------------------------------------------');
  console.log('size    :', bytes.length, 'bytes');
  console.log('overflow:', overflow.length ? overflow.join(', ') : 'none');
  console.log('warnings:', document.warnings.length ? document.warnings : 'none');
  console.log('charges :');
  for (const line of [...document.agentCharges, ...document.carrierCharges]) {
    if (line.label || line.amount) console.log(`  ${line.label} ${line.amount}`);
  }
  console.log('totals  :', display.freightage, '|', display.totalOther, '|', display.totalPrepaid);

  const comparison = await compareSample('../Outcome Sample/157-69001925+001.pdf', bytes);
  for (const text of comparison.missing) console.log(`MISSING  ${text}`);
  for (const run of comparison.shifted) {
    console.log(
      `SHIFT    ${run.text}  expected(${run.expectedX.toFixed(1)},${run.expectedY.toFixed(1)}) ours(${run.x},${run.y})`,
    );
  }

  console.log('--- comparison --------------------------------------------');
  console.log(`reference stamped runs: ${comparison.referenceRuns}`);
  console.log(`missing: ${comparison.missing.length}, shifted: ${comparison.shifted.length}`);
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
