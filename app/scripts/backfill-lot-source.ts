/**
 * Backfills a LOT created before "預覽與定義欄位" was stored with its workbook.
 *
 * Usage: npx tsx scripts/backfill-lot-source.ts <LOT ID> <flightplan.xlsx>
 *
 * The workbook is only written after the MAWB list and the key fields match the
 * stored rows, so an accidentally wrong file can never overwrite a LOT.
 */

import { readFile } from 'node:fs/promises';
import { inspectFlightPlan, parseFlightPlan } from '../src/shared/flightPlan';
import { assertLotId, lotId, readLot, saveFlightPlanSource, writeLot } from '../src/server/storage';

const [id, file] = process.argv.slice(2);
if (!id || !file) {
  console.error('用法：npx tsx scripts/backfill-lot-source.ts <LOT ID> <航班計劃表.xlsx>');
  process.exit(1);
}

const bytes = new Uint8Array(await readFile(file));
const lot = await readLot(assertLotId(id));
const flight = parseFlightPlan(bytes);
const first = flight.rows[0];
if (!first) throw new Error('航班計劃表沒有有效的 MAWB 列');
if (lotId(first.flightNo, first.flightDate) !== lot.id) {
  throw new Error(`檔案是 ${first.flightNo}/${first.flightDate}，與 LOT ${lot.id} 不符。`);
}

const stored = new Map(lot.rows.map((row) => [row.mawb, row]));
const mismatched = flight.rows.filter((row) => {
  const current = stored.get(row.mawb);
  return (
    !current ||
    current.destination !== row.destination ||
    current.flightDate !== row.flightDate ||
    current.pieces !== row.pieces ||
    current.grossWeight !== row.grossWeight
  );
});
if (flight.rows.length !== lot.rows.length || mismatched.length > 0) {
  throw new Error(
    `檔案與 LOT 的資料不同（檔案 ${flight.rows.length} 張、LOT ${lot.rows.length} 張、不符 ${
      mismatched.length
    } 張），為避免蓋掉資料已中止。`,
  );
}

await saveFlightPlanSource(lot.id, bytes);
lot.inspect = { fileName: lot.source.flightPlan, ...inspectFlightPlan(bytes) };
await writeLot(lot);
console.log(`已補上 ${lot.id} 的原始航班表與欄位預覽（${flight.rows.length} 張 MAWB）。`);
