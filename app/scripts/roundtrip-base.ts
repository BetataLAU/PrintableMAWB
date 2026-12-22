import { readFile } from 'node:fs/promises';
import { PDFDocument } from 'pdf-lib';

/**
 * M0 spike: verify that pdf-lib can load + save the Illustrator base PDF
 * (whose whole content sits inside an optional-content group "Layer 1")
 * without losing the form artwork.
 */
async function main(): Promise<void> {
  const src = process.argv[2] ?? 'assets/bases/CNEE_ORANGE.pdf';
  const out = process.argv[3] ?? '/tmp/base_roundtrip.pdf';

  const bytes = await readFile(src);
  const doc = await PDFDocument.load(bytes, { updateMetadata: false });
  const pages = doc.getPages();
  console.log('pages:', pages.length);

  for (const page of pages) {
    const { width, height } = page.getSize();
    const crop = page.getCropBox();
    console.log('media:', width.toFixed(3), height.toFixed(3));
    console.log('crop :', JSON.stringify(crop));
    console.log('content streams:', page.node.Contents() ? 'yes' : 'no');
  }

  const catalog = doc.catalog;
  console.log('catalog keys:', Object.keys(catalog).join(','));
  const saved = await doc.save({ useObjectStreams: true });
  const { writeFile } = await import('node:fs/promises');
  await writeFile(out, saved);
  console.log('in :', bytes.length, 'bytes');
  console.log('out:', saved.length, 'bytes ->', out);
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
