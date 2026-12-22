import { execFileSync } from 'node:child_process';
import { readFile, writeFile } from 'node:fs/promises';
import { createCanvas, loadImage } from '@napi-rs/canvas';

/**
 * Development-only pixel comparison. Both PDFs are rasterised by the OS
 * (macOS sips) so that non embedded standard fonts render consistently.
 */
interface Raster {
  width: number;
  height: number;
  data: Uint8ClampedArray;
}

async function rasterise(pdfPath: string, pngPath: string): Promise<Raster> {
  execFileSync('sips', ['-s', 'format', 'png', pdfPath, '--out', pngPath], { stdio: 'ignore' });
  const image = await loadImage(await readFile(pngPath));
  const canvas = createCanvas(image.width, image.height);
  const context = canvas.getContext('2d');
  context.drawImage(image, 0, 0);
  const data = context.getImageData(0, 0, image.width, image.height).data;
  return { width: image.width, height: image.height, data };
}

async function main(): Promise<void> {
  const [leftPath, rightPath, diffPath] = process.argv.slice(2);
  if (!leftPath || !rightPath) {
    throw new Error('usage: compare-pdf.ts <left.pdf> <right.pdf> [diff.png]');
  }

  const left = await rasterise(leftPath, '/tmp/compare-left.png');
  const right = await rasterise(rightPath, '/tmp/compare-right.png');
  if (left.width !== right.width || left.height !== right.height) {
    throw new Error(`size mismatch ${left.width}x${left.height} vs ${right.width}x${right.height}`);
  }

  const total = left.width * left.height;
  let differing = 0;
  const canvas = createCanvas(left.width, left.height);
  const context = canvas.getContext('2d');
  const diff = context.createImageData(left.width, left.height);

  for (let index = 0; index < total; index += 1) {
    const offset = index * 4;
    const dr = Math.abs((left.data[offset] ?? 0) - (right.data[offset] ?? 0));
    const dg = Math.abs((left.data[offset + 1] ?? 0) - (right.data[offset + 1] ?? 0));
    const db = Math.abs((left.data[offset + 2] ?? 0) - (right.data[offset + 2] ?? 0));
    const delta = Math.max(dr, dg, db);
    if (delta > 48) differing += 1;
    diff.data[offset] = delta > 48 ? 255 : left.data[offset] ?? 0;
    diff.data[offset + 1] = delta > 48 ? 0 : left.data[offset + 1] ?? 0;
    diff.data[offset + 2] = delta > 48 ? 0 : left.data[offset + 2] ?? 0;
    diff.data[offset + 3] = 255;
  }

  console.log(
    `pixels: ${left.width}x${left.height}, differing: ${differing} (${((differing / total) * 100).toFixed(3)}%)`,
  );

  if (diffPath) {
    context.putImageData(diff, 0, 0);
    await writeFile(diffPath, await canvas.encode('png'));
    console.log('diff image ->', diffPath);
  }
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});


main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
