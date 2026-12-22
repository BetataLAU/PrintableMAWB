import { createHash } from 'node:crypto';
import { copyFile, mkdir, readFile, readdir, rename, stat, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import type { FlightInspection } from '../shared/flightPlan';
import type { FlightRow, ListingBlock, MawbDisplay } from '../shared/types';
import { activeRevision, highestRevision, type RevisionLike } from '../shared/revisions';

export { activeRevision, highestRevision } from '../shared/revisions';

export interface RevisionRecord extends RevisionLike {
  rev: number;
  createdAt: string;
  base: string;
  hash: string;
  file: string;
  /** Template used when this PDF was generated (traceability). */
  templateId?: string;
  settingsVersion?: number;
}


/** Sheet snapshot shown in the "預覽與定義欄位" dialog. */
export interface StoredInspection extends FlightInspection {
  /** Name of the uploaded workbook. */
  fileName: string;
}

export interface LotRecord {
  id: string;
  flightNo: string;
  flightDate: string;
  destinations: string[];
  label: string;
  createdAt: string;
  updatedAt: string;
  source: { flightPlan: string; listing: string | null };
  /** Last inspection the user saw; lets an old LOT reopen the same preview. */
  inspect?: StoredInspection;
  /** Template chosen per MAWB prefix (empty = airline default). */
  profiles?: Record<string, string>;
  /** Template overrides for single MAWBs. */
  mawbProfiles?: Record<string, string>;
  /** Settings version used the last time this LOT was imported / remapped. */
  settingsVersion?: number;
  rows: FlightRow[];
  /** Listing blocks for this lot only (self contained for later recall). */
  listing: Record<string, ListingBlock>;
  overrides: Record<string, Partial<MawbDisplay>>;
  revisions: Record<string, RevisionRecord[]>;
}

export interface LotSummary {
  id: string;
  label: string;
  flightNo: string;
  flightDate: string;
  destinations: string[];
  mawbCount: number;
  generatedCount: number;
  updatedAt: string;
}

const DATA_DIR = process.env.DATA_DIR ?? join(process.cwd(), 'data');
const ASSET_BASE = join(process.cwd(), 'assets', 'bases');
const LOT_ID_PATTERN = /^[A-Za-z0-9_-]+$/u;
const PDF_NAME_PATTERN = /^[A-Za-z0-9._+-]+$/u;

/** Rejects ids that could escape data/lots (e.g. "../"). */
export function assertLotId(id: string): string {
  if (!LOT_ID_PATTERN.test(id)) throw new Error('LOT ID 不合法');
  return id;
}

function assertPdfName(fileName: string): string {
  if (!PDF_NAME_PATTERN.test(fileName)) throw new Error('PDF 檔名不合法');
  return fileName;
}

export function dataPath(...parts: string[]): string {
  return join(DATA_DIR, ...parts);
}

export function lotId(flightNo: string, flightDate: string): string {
  return `${flightNo.replace(/[^A-Z0-9]/giu, '')}_${flightDate}`;
}

export function revisionFileName(mawb: string, rev: number): string {
  return `${mawb.slice(0, 3)}-${mawb.slice(3)}+${String(rev).padStart(3, '0')}.pdf`;
}

export function hashPayload(value: unknown): string {
  return createHash('sha1').update(JSON.stringify(value)).digest('hex');
}

async function exists(path: string): Promise<boolean> {
  try {
    await stat(path);
    return true;
  } catch {
    return false;
  }
}

export async function ensureDataDirs(): Promise<void> {
  await mkdir(dataPath('lots'), { recursive: true });
  await mkdir(dataPath('bases'), { recursive: true });
  const bases = await readdir(dataPath('bases')).catch(() => [] as string[]);
  if (bases.some((file) => file.toLowerCase().endsWith('.pdf'))) return;
  await copyFile(join(ASSET_BASE, 'CNEE_ORANGE.pdf'), dataPath('bases', 'CNEE_ORANGE.pdf'));
}

async function writeAtomic(path: string, data: string | Uint8Array): Promise<void> {
  const temporary = `${path}.tmp`;
  await writeFile(temporary, data);
  await rename(temporary, path);
}

export async function readLot(id: string): Promise<LotRecord> {
  assertLotId(id);
  const raw = await readFile(dataPath('lots', id, 'lot.json'), 'utf8');
  return JSON.parse(raw) as LotRecord;
}

export async function writeLot(lot: LotRecord): Promise<void> {
  assertLotId(lot.id);
  await mkdir(dataPath('lots', lot.id, 'pdf'), { recursive: true });
  await writeAtomic(dataPath('lots', lot.id, 'lot.json'), JSON.stringify(lot, null, 2));
}

export async function listLots(): Promise<LotSummary[]> {
  const entries = await readdir(dataPath('lots'), { withFileTypes: true }).catch(() => []);
  const summaries: LotSummary[] = [];
  for (const entry of entries) {
    if (!entry.isDirectory()) continue;
    const lot = await readLot(entry.name).catch(() => null);
    if (!lot) continue;
    summaries.push({
      id: lot.id,
      label: lot.label,
      flightNo: lot.flightNo,
      flightDate: lot.flightDate,
      destinations: lot.destinations,
      mawbCount: lot.rows.length,
      generatedCount: Object.values(lot.revisions).filter(
        (records) => activeRevision(records) !== null,
      ).length,
      updatedAt: lot.updatedAt,
    });
  }
  return summaries.sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
}

/** Every stored LOT record (used by the settings "從現有 LOT 反推"). */
export async function readAllLots(): Promise<LotRecord[]> {
  const entries = await readdir(dataPath('lots'), { withFileTypes: true }).catch(() => []);
  const lots: LotRecord[] = [];
  for (const entry of entries) {
    if (!entry.isDirectory()) continue;
    const lot = await readLot(entry.name).catch(() => null);
    if (lot) lots.push(lot);
  }
  return lots;
}

export async function savePdf(id: string, fileName: string, bytes: Uint8Array): Promise<void> {
  assertLotId(id);
  assertPdfName(fileName);
  await mkdir(dataPath('lots', id, 'pdf'), { recursive: true });
  await writeAtomic(dataPath('lots', id, 'pdf', fileName), bytes);
}

export async function readPdf(id: string, fileName: string): Promise<Uint8Array> {
  assertLotId(id);
  assertPdfName(fileName);
  return new Uint8Array(await readFile(dataPath('lots', id, 'pdf', fileName)));
}

export async function listBases(): Promise<{ id: string; file: string }[]> {
  const files = await readdir(dataPath('bases')).catch(() => [] as string[]);
  return files
    .filter((file) => file.toLowerCase().endsWith('.pdf'))
    .map((file) => ({ id: file.replace(/\.pdf$/iu, ''), file }))
    .sort((a, b) => a.id.localeCompare(b.id));
}

export async function readBase(id: string): Promise<Uint8Array> {
  const safe = id.replace(/[^A-Za-z0-9_-]/gu, '');
  const path = dataPath('bases', `${safe}.pdf`);
  if (!(await exists(path))) throw new Error(`找不到底圖 ${id}`);
  return new Uint8Array(await readFile(path));
}

/** Fixed name: the original extension is irrelevant, SheetJS reads the bytes. */
const FLIGHT_PLAN_SOURCE = 'flightplan.xlsx';

/** Keeps the uploaded workbook so an old LOT can be inspected/re-mapped later. */
export async function saveFlightPlanSource(id: string, bytes: Uint8Array): Promise<void> {
  assertLotId(id);
  await mkdir(dataPath('lots', id, 'source'), { recursive: true });
  await writeAtomic(dataPath('lots', id, 'source', FLIGHT_PLAN_SOURCE), bytes);
}

export async function readFlightPlanSource(id: string): Promise<Uint8Array> {
  assertLotId(id);
  const path = dataPath('lots', id, 'source', FLIGHT_PLAN_SOURCE);
  if (!(await exists(path))) {
    throw new Error('這個 LOT 沒有保留原始航班計劃表，請用「新增 / 更新 LOT」重新匯入一次。');
  }
  return new Uint8Array(await readFile(path));
}

/** True when this LOT kept its uploaded (or rebuilt) workbook. */
export async function hasFlightPlanSource(id: string): Promise<boolean> {
  assertLotId(id);
  return exists(dataPath('lots', id, 'source', FLIGHT_PLAN_SOURCE));
}

/**
 * ZIP name for the whole lot. Multiple destinations are appended so a flight
 * with several stations does not produce an ambiguous file name.
 */
export function zipFileName(lot: Pick<LotRecord, 'label' | 'destinations'>): string {
  const base = lot.label.replace(/[\\/:*?"<>|]/gu, '-');
  const destinations = lot.destinations.length > 1 ? `_${lot.destinations.join('-')}` : '';
  return `${base}${destinations}.zip`;
}
