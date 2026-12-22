import { execFileSync } from 'node:child_process';
import { readFile, writeFile } from 'node:fs/promises';
import { createCanvas, loadImage } from '@napi-rs/canvas';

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
  return {
    width: image.width,
    height: image.height,
    data: context.getImageData(0, 0, image.width, image.height).data,
  };
}

/** Finds the vertical shift (in pixels) that best aligns B onto A. */
function bestShift(a: Raster, b: Raster): { dy: number; score: number } {
  let best = { dy: 0, score: -1 };
  for (let dy = -40; dy <= 40; dy += 1) {
    let matches = 0;
    for (let y = 60; y < a.height - 60; y += 2) {
      const by = y - dy;
      if (by < 0 || by >= b.height) continue;
      for (let x = 20; x < a.width - 20; x += 2) {
        const ai = (y * a.width + x) * 4;
        const bi = (by * b.width + x) * 4;
        const diff =
          Math.abs((a.data[ai] ?? 0) - (b.data[bi] ?? 0)) +
          Math.abs((a.data[ai + 1] ?? 0) - (b.data[bi + 1] ?? 0)) +
          Math.abs((a.data[ai + 2] ?? 0) - (b.data[bi + 2] ?? 0));
        if (diff < 24) matches += 1;
      }
    }
    if (matches > best.score) best = { dy, score: matches };
  }
  return best;
}

async function main(): Promise<void> {
  const [aPath, bPath] = process.argv.slice(2);
  if (!aPath || !bPath) throw new Error('usage: measure-shift.ts <a.pdf> <b.pdf>');
  const a = await rasterise(aPath, '/tmp/shift-a.png');
  const b = await rasterise(bPath, '/tmp/shift-b.png');
  const result = bestShift(a, b);
  // PDF y axis points up, image y axis points down.
  console.log(`best image dy=${result.dy}px -> pdf dy=${-result.dy}pt (score ${result.score})`);
  await writeFile('/tmp/shift-result.txt', JSON.stringify(result));
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
