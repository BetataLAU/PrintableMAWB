/*
 * stamp.js - overlay one PDF page on top of another (pdftk "stamp" replacement)
 *
 * Usage:
 *   node stamp.js <basePdf> <overlayPdf> <outPdf>
 *
 * The base PDF (the pre-printed MAWB form) becomes the page background and the
 * overlay PDF (the page exported by Excel) is drawn on top of it, at the same
 * origin and 1:1 scale - exactly what "pdftk base.pdf stamp overlay.pdf" did.
 *
 * Requires pdf-lib.min.js in the same folder (no npm install needed).
 */
'use strict';

const fs = require('fs');
const path = require('path');

// pdf-lib.min.js is loaded manually (not with require) so the script also works
// from UNC paths such as \\Mac\\Home\\Desktop\\... in Parallels.
let PDFLib;
try {
  const libSource = fs.readFileSync(path.join(__dirname, 'pdf-lib.min.js'), 'utf8');
  const libModule = { exports: {} };
  const factory = new Function('module', 'exports', 'require', libSource);
  factory(libModule, libModule.exports, require);
  PDFLib = libModule.exports;
} catch (e) {
  console.error('Cannot load pdf-lib.min.js next to stamp.js: ' + e.message);
  process.exit(2);
}

const { PDFDocument } = PDFLib;

async function main() {
  const args = process.argv.slice(2);
  if (args.length < 3) {
    console.error('Usage: node stamp.js <basePdf> <overlayPdf> <outPdf>');
    process.exit(2);
  }
  const [basePath, overlayPath, outPath] = args;

  if (!fs.existsSync(basePath)) {
    console.error('Base PDF not found: ' + basePath);
    process.exit(3);
  }
  if (!fs.existsSync(overlayPath)) {
    console.error('Overlay PDF not found: ' + overlayPath);
    process.exit(3);
  }

  const baseDoc = await PDFDocument.load(fs.readFileSync(basePath), {
    updateMetadata: false,
    throwOnInvalidObject: false,
  });
  const overlayDoc = await PDFDocument.load(fs.readFileSync(overlayPath), {
    updateMetadata: false,
    throwOnInvalidObject: false,
  });

  const baseCount = baseDoc.getPageCount();
  const overlayCount = overlayDoc.getPageCount();
  if (baseCount < 1 || overlayCount < 1) {
    console.error('Both PDFs must contain at least one page.');
    process.exit(4);
  }

  // Make sure the base has a page for every overlay page (normally both are 1).
  while (baseDoc.getPageCount() < overlayCount) {
    const src = baseDoc.getPage(0);
    baseDoc.addPage([src.getWidth(), src.getHeight()]);
  }

  // Alignment of the Excel-exported overlay onto the MAWB base form.
  //
  // The Excel overlay comes out as an A4 PDF whose layout is slightly
  // different from the pre-printed MAWB form, so drawing it 1:1 at the page
  // origin makes every field sit too low (and progressively lower towards the
  // bottom of the page), overlapping the orange labels and rules.
  //
  // These coefficients were measured from the correct historical sample
  // (Outcome Sample/157-69001925+001.pdf, with its embedded form transform
  // removed) so each overlay value lands in the same location relative to the
  // orange form boxes. The overlay coordinates (in points) are mapped as:
  //   x' = xOffset + xScale * x       (about +3.4% horizontally)
  //   y' = yOffset + yScale * y       (about -1.5% vertically, shifted up)
  const ALIGN = {
    xScale: 1.033926,
    xOffset: -0.6061,
    yScale: 0.984668,
    yOffset: 25.8772,
  };

  for (let i = 0; i < overlayCount; i++) {
    const target = baseDoc.getPage(i);
    const overlayPage = overlayDoc.getPage(i);

    const [embedded] = await baseDoc.embedPages([overlayPage]);
    target.drawPage(embedded, {
      x: ALIGN.xOffset,
      y: ALIGN.yOffset,
      xScale: ALIGN.xScale,
      yScale: ALIGN.yScale,
    });
  }

  const bytes = await baseDoc.save({ useObjectStreams: true });
  fs.writeFileSync(outPath, bytes);
  console.log('OK ' + outPath);
}

main().catch((err) => {
  console.error('STAMP FAILED: ' + (err && err.message ? err.message : String(err)));
  process.exit(1);
});
