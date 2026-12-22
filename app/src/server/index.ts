import { createReadStream } from 'node:fs';
import { readFile, stat } from 'node:fs/promises';
import { join } from 'node:path';
import archiver from 'archiver';
import Fastify, { type FastifyReply } from 'fastify';
import multipart from '@fastify/multipart';
import fastifyStatic from '@fastify/static';
import { assembleMawb } from '../shared/assemble';
import { parseChangelog } from '../shared/changelog';
import { formatMawb } from '../shared/mawbNumber';
import { findOrphanMawbs } from '../shared/orphans';
import { applyOverrides } from '../shared/overrides';
import { FLIGHT_FIELDS, type FlightField } from '../shared/flightFields';
import { parseFlightPlan, inspectFlightPlan, FlightPlanColumnError } from '../shared/flightPlan';
import { inspectStoredRows } from '../shared/legacyInspection';
import { workbookFromRows } from '../shared/legacyWorkbook';
import { parseListing } from '../shared/listing';
import { findFlightPlanIssues, isFlightPlanRowComplete } from '../shared/validation';
import { renderMawbPdf, RENDER_VERSION } from '../shared/pdf/render';
import { resolveRules, templateFor } from '../shared/settings/resolve';
import { searchTemplates } from '../shared/settings/search';
import { applyDerive, deriveFromLots } from '../shared/settings/derive';
import type { MawbRules, Settings } from '../shared/settings/types';
import type { TactCityRow } from '../shared/tact/parse';
import type { FlightRow, MawbDisplay } from '../shared/types';
import { parseTactPdf } from './tactImport';
import {
  activeRevision,
  dataPath,
  ensureDataDirs,
  hashPayload,
  hasFlightPlanSource,
  highestRevision,
  listBases,
  listLots,
  lotId,
  readAllLots,
  readBase,
  readFlightPlanSource,
  readLot,
  readPdf,
  revisionFileName,
  saveFlightPlanSource,
  savePdf,
  writeLot,
  zipFileName,
  type LotRecord,
  type StoredInspection,
} from './storage';
import {
  loadSettings,
  resetSettings,
  saveSettings,
  SettingsConflictError,
  SettingsValidationError,
} from './settingsStore';

const app = Fastify({ logger: true, bodyLimit: 8 * 1024 * 1024 });
await app.register(multipart, { limits: { fileSize: 80 * 1024 * 1024 } });

const MONTHS = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];

function lotLabel(flightNo: string, flightDate: string): string {
  const [, month, day] = flightDate.split('-');
  return `${flightNo}/${day}-${MONTHS[Number(month) - 1] ?? ''}`;
}

/** Keeps only known flight fields with integer column indexes. */
function toMapping(value: unknown): Partial<Record<FlightField, number>> | undefined {
  if (!value || typeof value !== 'object') return undefined;
  const source = value as Record<string, unknown>;
  const mapping: Partial<Record<FlightField, number>> = {};
  for (const field of FLIGHT_FIELDS) {
    const column = source[field];
    if (typeof column === 'number' && Number.isInteger(column)) mapping[field] = column;
  }
  return mapping;
}

/** Validates the mapping JSON sent by the import screen. */
function parseMapping(raw: string | null): Partial<Record<FlightField, number>> | undefined {
  if (!raw) return undefined;
  try {
    return toMapping(JSON.parse(raw));
  } catch {
    throw new Error('欄位對應格式錯誤，請重新整理頁面再試。');
  }
}

/** Accepts the "資料起始列" value from a multipart field or a JSON body. */
function parseDataStart(value: unknown): number | undefined {
  if (value === null || value === undefined || value === '') return undefined;
  const parsed = Number(value);
  if (!Number.isFinite(parsed) || parsed < 1) return undefined;
  return Math.round(parsed);
}

/** Read-only sheet view stored with the LOT so an old LOT can reopen it. */
function inspectWorkbook(
  bytes: Uint8Array,
  fileName: string,
  options: { mapping?: Partial<Record<FlightField, number>>; dataStartRow?: number },
): StoredInspection {
  return { fileName, ...inspectFlightPlan(bytes, options) };
}

/**
 * Workbook behind the mapping dialog: the uploaded file, or a sheet rebuilt from
 * the stored rows for LOTs created before sources were kept.
 */
async function inspectionSource(
  lot: LotRecord,
): Promise<{ bytes: Uint8Array; rebuilt: boolean }> {
  if (await hasFlightPlanSource(lot.id)) {
    return { bytes: await readFlightPlanSource(lot.id), rebuilt: lot.inspect?.rebuilt === true };
  }
  return { bytes: workbookFromRows(lot.rows), rebuilt: true };
}

function latestRevision(lot: LotRecord, mawb: string) {
  return activeRevision(lot.revisions[mawb]);
}

/**
 * Hash input for "unchanged" detection. `securityStatement` was added later, so
 * an empty value is omitted to keep older revisions' hashes identical.
 */
function displayForHash(display: MawbDisplay): MawbDisplay {
  if (display.securityStatement) return display;
  const { securityStatement: _ignored, ...rest } = display;
  return rest as MawbDisplay;
}

/** Template rules for one row: MAWB override → LOT prefix → airline default. */
function rulesFor(settings: Settings, lot: LotRecord, row: FlightRow): MawbRules | null {
  const prefix = row.mawb.slice(0, 3);
  const template = templateFor(settings, prefix, lot.mawbProfiles?.[row.mawb] ?? lot.profiles?.[prefix]);
  return template
    ? resolveRules(
        settings,
        template.id,
        row.destination.trim().toUpperCase(),
        row.flightDate,
      )
    : null;
}

function buildFor(
  lot: LotRecord,
  mawb: string,
  settings: Settings,
): { row: FlightRow; display: MawbDisplay; warnings: string[]; templateId: string | null } {
  const row = lot.rows.find((item) => item.mawb === mawb);
  if (!row) throw new Error(`LOT 內找不到 MAWB ${formatMawb(mawb)}`);
  const rules = rulesFor(settings, lot, row);
  const assembled = assembleMawb(
    row,
    lot.listing[mawb] ?? null,
    lot.overrides[mawb] ?? {},
    { rules: rules ?? undefined },
  );
  return {
    row,
    display: assembled.display,
    warnings: assembled.warnings,
    templateId: rules?.templateId ?? null,
  };
}

/** Rule based display without overrides, used to prune redundant edits. */
function buildDefaultDisplay(lot: LotRecord, mawb: string, settings: Settings): MawbDisplay {
  const row = lot.rows.find((item) => item.mawb === mawb);
  if (!row) throw new Error(`LOT 內找不到 MAWB ${formatMawb(mawb)}`);
  const rules = rulesFor(settings, lot, row);
  return assembleMawb(row, lot.listing[mawb] ?? null, {}, { rules: rules ?? undefined }).display;
}

function summarize(lot: LotRecord): Record<string, unknown> {
  return {
    id: lot.id,
    label: lot.label,
    flightNo: lot.flightNo,
    flightDate: lot.flightDate,
    destinations: lot.destinations,
    rows: lot.rows.map((row) => {
      const revision = latestRevision(lot, row.mawb);
      return {
        mawb: formatMawb(row.mawb),
        digits: row.mawb,
        destination: row.destination,
        pieces: row.pieces,
        grossWeight: row.grossWeight,
        cbm: row.cbm,
        hasListing: Boolean(lot.listing[row.mawb]),
        hasOverrides: Boolean(lot.overrides[row.mawb]),
        complete: isFlightPlanRowComplete(row),
        missing: findFlightPlanIssues(row),
        rev: revision?.rev ?? 0,
        generatedAt: revision?.createdAt ?? null,
      };
    }),
    orphans: findOrphanMawbs(lot),
    /** Template selected per prefix (frontend maps these to labels). */
    profiles: lot.profiles ?? {},
    mawbProfiles: lot.mawbProfiles ?? {},
    settingsVersion: lot.settingsVersion ?? null,
    /** Legacy LOTs have no snapshot: rebuild a read-only preview from their rows. */
    inspect: lot.inspect ?? inspectStoredRows(lot.rows),
  };
}

app.get('/api/lots', async () => ({ lots: await listLots() }));

app.get('/api/bases', async () => ({ bases: await listBases() }));

app.get('/api/changelog', async () => {
  const markdown = await readFile(join(process.cwd(), 'CHANGELOG.md'), 'utf8').catch(() => '');
  const entries = parseChangelog(markdown);
  return { latest: entries[0]?.title ?? null, entries };
});

function settingsMeta(settings: Settings, seeded: boolean) {
  return { version: settings.version, updatedAt: settings.updatedAt, seeded };
}

/** Maps settings errors to the status codes the settings page expects. */
function sendSettingsError(reply: FastifyReply, error: unknown) {
  if (error instanceof SettingsValidationError) {
    return reply
      .code(400)
      .send({ error: error.message, errors: error.errors, warnings: error.warnings });
  }
  if (error instanceof SettingsConflictError) {
    return reply.code(409).send({ error: error.message, currentVersion: error.currentVersion });
  }
  return reply.code(400).send({ error: (error as Error).message });
}

app.get('/api/settings', async () => {
  const loaded = await loadSettings();
  return { settings: loaded.settings, meta: settingsMeta(loaded.settings, loaded.seeded) };
});

app.put('/api/settings', async (request, reply) => {
  const body = (request.body ?? {}) as { settings?: unknown; baseVersion?: number };
  try {
    const settings = await saveSettings(body.settings, { baseVersion: body.baseVersion });
    return { settings, meta: settingsMeta(settings, false) };
  } catch (error) {
    return sendSettingsError(reply, error);
  }
});

app.post('/api/settings/reset', async (request, reply) => {
  const body = (request.body ?? {}) as { baseVersion?: number };
  try {
    const settings = await resetSettings(body.baseVersion);
    return { settings, meta: settingsMeta(settings, false) };
  } catch (error) {
    return sendSettingsError(reply, error);
  }
});

app.get('/api/settings/export', async (_request, reply) => {
  const { settings } = await loadSettings();
  reply.header('Content-Disposition', 'attachment; filename="mawb-settings.json"');
  return reply.type('application/json').send(JSON.stringify(settings, null, 2));
});

app.post('/api/settings/import', async (request, reply) => {
  const body = (request.body ?? {}) as { settings?: unknown };
  try {
    const settings = await saveSettings(body.settings);
    return { settings, meta: settingsMeta(settings, false) };
  } catch (error) {
    return sendSettingsError(reply, error);
  }
});

/**
 * Parses TACT rate-book PDFs and returns the cities (general rates only).
 * Nothing is saved: the client merges them into the pending list and the user
 * presses 儲存 as usual.
 */
app.post('/api/settings/tact-import', async (request, reply) => {
  try {
    const cities: TactCityRow[] = [];
    for await (const part of request.parts()) {
      if (part.type !== 'file' || part.fieldname !== 'tactPdf') continue;
      const bytes = new Uint8Array(await part.toBuffer());
      cities.push(...(await parseTactPdf(bytes)));
    }
    if (cities.length === 0) {
      throw new Error('沒有讀到任何城市費率，請確認檔案是 TACT rate book PDF。');
    }
    return { cities };
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

app.get('/api/templates', async (request) => {
  const { q } = request.query as { q?: string };
  const { settings } = await loadSettings();
  return { templates: searchTemplates(settings, q ?? '') };
});

/** Dry-run of "從現有 LOT 反推" (does not change anything). */
app.post('/api/settings/derive', async () => {
  const { settings } = await loadSettings();
  const result = deriveFromLots(await readAllLots(), settings);
  return { result, meta: settingsMeta(settings, false) };
});

app.post('/api/settings/derive/apply', async (request, reply) => {
  const body = (request.body ?? {}) as { assignLots?: boolean; baseVersion?: number };
  try {
    const { settings } = await loadSettings();
    const lots = await readAllLots();
    const result = deriveFromLots(lots, settings);
    const applied = applyDerive(settings, result);
    const saved = await saveSettings(applied.settings, {
      baseVersion: body.baseVersion ?? settings.version,
    });

    let assigned = 0;
    if (body.assignLots) {
      for (const lot of lots) {
        const profiles = { ...(lot.profiles ?? {}) };
        let changed = false;
        for (const row of lot.rows) {
          const prefix = row.mawb.slice(0, 3);
          if (profiles[prefix]) continue;
          const template = templateFor(saved, prefix);
          if (template) {
            profiles[prefix] = template.id;
            changed = true;
          }
        }
        if (changed) {
          lot.profiles = profiles;
          lot.settingsVersion = saved.version;
          await writeLot(lot);
          assigned += 1;
        }
      }
    }

    return {
      settings: saved,
      created: applied.created,
      result,
      assigned,
      meta: settingsMeta(saved, false),
    };
  } catch (error) {
    return sendSettingsError(reply, error);
  }
});

/** Chooses the template for one airline prefix inside a LOT. */
app.patch('/api/lots/:id/profiles', async (request, reply) => {
  const { id } = request.params as { id: string };
  const body = (request.body ?? {}) as { prefix?: string; templateId?: string };
  try {
    const lot = await readLot(id);
    const { settings } = await loadSettings();
    const prefix = String(body.prefix ?? '').trim();
    if (!prefix) throw new Error('缺少航空公司 prefix');
    const templateId = String(body.templateId ?? '');
    if (templateId) {
      const template = settings.templates[templateId];
      if (!template) throw new Error('找不到模板');
      if (template.prefix !== prefix) throw new Error('模板的航空公司與這個 prefix 不符');
      lot.profiles = { ...(lot.profiles ?? {}), [prefix]: templateId };
    } else if (lot.profiles) {
      delete lot.profiles[prefix];
    }
    lot.settingsVersion = settings.version;
    lot.updatedAt = new Date().toISOString();
    await writeLot(lot);
    return summarize(lot);
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

/** Overrides the template for a single MAWB (rare, e.g. a different agent). */
app.patch('/api/lots/:id/mawbs/:mawb/profile', async (request, reply) => {
  const { id, mawb } = request.params as { id: string; mawb: string };
  const body = (request.body ?? {}) as { templateId?: string };
  try {
    const lot = await readLot(id);
    const { settings } = await loadSettings();
    const row = lot.rows.find((item) => item.mawb === mawb);
    if (!row) throw new Error(`LOT 內找不到 MAWB ${formatMawb(mawb)}`);
    const templateId = String(body.templateId ?? '');
    if (templateId) {
      const template = settings.templates[templateId];
      if (!template) throw new Error('找不到模板');
      if (template.prefix !== mawb.slice(0, 3)) {
        throw new Error('模板的航空公司與這張 MAWB 不符');
      }
      lot.mawbProfiles = { ...(lot.mawbProfiles ?? {}), [mawb]: templateId };
    } else if (lot.mawbProfiles) {
      delete lot.mawbProfiles[mawb];
    }
    lot.updatedAt = new Date().toISOString();
    await writeLot(lot);
    const built = buildFor(lot, mawb, settings);
    return {
      display: built.display,
      warnings: built.warnings,
      templateId: built.templateId,
      revisions: lot.revisions[mawb] ?? [],
      overrides: lot.overrides[mawb] ?? {},
    };
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

app.get('/api/lots/:id', async (request, reply) => {
  const { id } = request.params as { id: string };
  try {
    return summarize(await readLot(id));
  } catch {
    return reply.code(404).send({ error: `找不到 LOT ${id}` });
  }
});

app.get('/api/lots/:id/mawbs/:mawb', async (request, reply) => {
  const { id, mawb } = request.params as { id: string; mawb: string };
  try {
    const lot = await readLot(id);
    const { settings } = await loadSettings();
    const { display, warnings, templateId } = buildFor(lot, mawb, settings);
    return {
      display,
      warnings,
      templateId,
      revisions: lot.revisions[mawb] ?? [],
      overrides: lot.overrides[mawb] ?? {},
    };
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

app.patch('/api/lots/:id/mawbs/:mawb', async (request, reply) => {
  const { id, mawb } = request.params as { id: string; mawb: string };
  try {
    const lot = await readLot(id);
    const { settings } = await loadSettings();
    if (!lot.rows.some((row) => row.mawb === mawb)) throw new Error('MAWB 不存在');
    const defaults = buildDefaultDisplay(lot, mawb, settings);
    const next = applyOverrides(
      defaults,
      lot.overrides[mawb] ?? {},
      request.body as Partial<MawbDisplay>,
    );
    if (Object.keys(next).length > 0) lot.overrides[mawb] = next;
    else delete lot.overrides[mawb];
    lot.updatedAt = new Date().toISOString();
    await writeLot(lot);
    return { display: buildFor(lot, mawb, settings).display, overrides: lot.overrides[mawb] ?? {} };
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

app.delete('/api/lots/:id/mawbs/:mawb', async (request, reply) => {
  const { id, mawb } = request.params as { id: string; mawb: string };
  try {
    const lot = await readLot(id);
    const { settings } = await loadSettings();
    delete lot.overrides[mawb];
    lot.updatedAt = new Date().toISOString();
    await writeLot(lot);
    return { display: buildFor(lot, mawb, settings).display };
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

app.post('/api/flight-plan/inspect', async (request, reply) => {
  try {
    let bytes: Buffer | null = null;
    let fileName = 'flightplan.xlsx';
    let dataStartRaw: string | null = null;
    let mappingRaw: string | null = null;

    for await (const part of request.parts()) {
      if (part.type === 'field') {
        if (part.fieldname === 'dataStartRow') dataStartRaw = String(part.value ?? '');
        if (part.fieldname === 'mapping') mappingRaw = String(part.value ?? '');
        continue;
      }
      if (part.fieldname === 'flightPlan') {
        bytes = await part.toBuffer();
        fileName = part.filename;
      }
    }
    if (!bytes) throw new Error('缺少航班計劃表檔案');

    const inspection = inspectWorkbook(new Uint8Array(bytes), fileName, {
      mapping: parseMapping(mappingRaw),
      dataStartRow: parseDataStart(dataStartRaw),
    });
    return { inspect: inspection };
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

app.post('/api/lots', async (request, reply) => {
  let flightBytes: Buffer | null = null;
  let listingBytes: Buffer | null = null;
  let flightName = 'flightplan.xlsx';
  let listingName: string | null = null;
  let mappingRaw: string | null = null;
  let dataStartRaw: string | null = null;

  try {
    for await (const part of request.parts()) {
      if (part.type === 'field') {
        if (part.fieldname === 'mapping') mappingRaw = String(part.value ?? '');
        if (part.fieldname === 'dataStartRow') dataStartRaw = String(part.value ?? '');
        continue;
      }
      const buffer = await part.toBuffer();
      if (part.fieldname === 'flightPlan') {
        flightBytes = buffer;
        flightName = part.filename;
      } else if (part.fieldname === 'listing') {
        listingBytes = buffer;
        listingName = part.filename;
      }
    }
    if (!flightBytes) throw new Error('缺少航班計劃表檔案');

    const mapping = parseMapping(mappingRaw);
    const dataStartRow = parseDataStart(dataStartRaw);
    const flight = parseFlightPlan(new Uint8Array(flightBytes), { mapping, dataStartRow });
    const first = flight.rows[0];
    if (!first) throw new Error('航班計劃表沒有有效的 MAWB 列');

    const id = lotId(first.flightNo, first.flightDate);
    const existing = await readLot(id).catch(() => null);
    const lot: LotRecord = existing ?? {
      id,
      flightNo: first.flightNo,
      flightDate: first.flightDate,
      destinations: [],
      label: lotLabel(first.flightNo, first.flightDate),
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
      source: { flightPlan: flightName, listing: null },
      rows: [],
      listing: {},
      overrides: {},
      revisions: {},
    };

    lot.flightNo = first.flightNo;
    lot.flightDate = first.flightDate;
    lot.label = lotLabel(first.flightNo, first.flightDate);
    lot.rows = flight.rows;
    lot.destinations = [...new Set(flight.rows.map((row) => row.destination))];
    lot.source.flightPlan = flightName;
    lot.updatedAt = new Date().toISOString();

    if (listingBytes) {
      const listing = parseListing(new Uint8Array(listingBytes), {
        flightDate: first.flightDate,
      });
      lot.listing = {};
      for (const row of flight.rows) {
        const block = listing.blocks.get(row.mawb);
        if (block) lot.listing[row.mawb] = block;
      }
      lot.source.listing = listingName;
      if (listing.warnings.length) app.log.warn(listing.warnings.join(' / '));
    }

    await saveFlightPlanSource(id, new Uint8Array(flightBytes));
    lot.inspect = inspectWorkbook(new Uint8Array(flightBytes), flightName, {
      mapping,
      dataStartRow,
    });
    await writeLot(lot);
    return {
      ...summarize(lot),
      warnings: flight.warnings,
    };
  } catch (error) {
    if (error instanceof FlightPlanColumnError) {
      return reply.code(400).send({
        error: error.message,
        needMapping: true,
        inspect: flightBytes
          ? inspectWorkbook(new Uint8Array(flightBytes), flightName, {
              dataStartRow: parseDataStart(dataStartRaw),
            })
          : undefined,
      });
    }
    return reply.code(400).send({ error: (error as Error).message });
  }
});

/** Reopens the workbook of an existing LOT ("預覽與定義欄位"). */
app.post('/api/lots/:id/flight-plan/inspect', async (request, reply) => {
  const { id } = request.params as { id: string };
  const body = (request.body ?? {}) as { mapping?: unknown; dataStartRow?: unknown };
  try {
    const lot = await readLot(id);
    const source = await inspectionSource(lot);
    const inspection = inspectWorkbook(source.bytes, lot.source.flightPlan, {
      mapping: toMapping(body.mapping),
      dataStartRow: parseDataStart(body.dataStartRow),
    });
    if (source.rebuilt) inspection.rebuilt = true;
    return { inspect: inspection };
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

/** Re-reads the workbook with a new mapping, keeping versions/overrides. */
app.post('/api/lots/:id/remap', async (request, reply) => {
  const { id } = request.params as { id: string };
  const body = (request.body ?? {}) as { mapping?: unknown; dataStartRow?: unknown };
  try {
    const lot = await readLot(id);
    const mapping = toMapping(body.mapping);
    const dataStartRow = parseDataStart(body.dataStartRow);
    const source = await inspectionSource(lot);
    if (source.rebuilt && !(await hasFlightPlanSource(lot.id))) {
      // Keep the rebuilt sheet so later re-maps start from the same columns.
      await saveFlightPlanSource(lot.id, source.bytes);
    }
    const flight = parseFlightPlan(source.bytes, { mapping, dataStartRow });
    const first = flight.rows[0];
    if (!first) throw new Error('航班計劃表沒有有效的 MAWB 列');
    if (lotId(first.flightNo, first.flightDate) !== lot.id) {
      const found = lotLabel(first.flightNo, first.flightDate);
      throw new Error(`原始航班表是 ${found}，與這個 LOT 不符，請改用「新增 / 更新 LOT」重新匯入。`);
    }
    lot.rows = flight.rows;
    lot.destinations = [...new Set(flight.rows.map((row) => row.destination))];
    lot.inspect = inspectWorkbook(source.bytes, lot.source.flightPlan, { mapping, dataStartRow });
    if (source.rebuilt) lot.inspect.rebuilt = true;
    lot.updatedAt = new Date().toISOString();
    await writeLot(lot);
    return { ...summarize(lot), warnings: flight.warnings };
  } catch (error) {
    if (error instanceof FlightPlanColumnError) {
      return reply.code(400).send({ error: error.message, needMapping: true });
    }
    return reply.code(400).send({ error: (error as Error).message });
  }
});

app.post('/api/lots/:id/preview', async (request, reply) => {
  const { id } = request.params as { id: string };
  const body = request.body as { mawb?: string; base?: string; display?: Partial<MawbDisplay> };
  try {
    if (!body.mawb) throw new Error('缺少 MAWB');
    const lot = await readLot(id);
    const { settings } = await loadSettings();
    const built = buildFor(lot, body.mawb, settings);
    const display = { ...built.display, ...(body.display ?? {}) };
    const base = await readBase(body.base ?? 'CNEE_ORANGE');
    const rendered = await renderMawbPdf(base, display);
    return reply.type('application/pdf').send(Buffer.from(rendered.bytes));
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

app.post('/api/lots/:id/generate', async (request, reply) => {
  const { id } = request.params as { id: string };
  const body = request.body as { mawbs?: string[]; base?: string };
  try {
    const lot = await readLot(id);
    const { settings } = await loadSettings();
    const baseId = body.base ?? 'CNEE_ORANGE';
    const useAllComplete = !body.mawbs?.length;
    const targets = useAllComplete
      ? lot.rows.filter(isFlightPlanRowComplete).map((row) => row.mawb)
      : body.mawbs ?? [];
    const skipped = useAllComplete
      ? lot.rows.filter((row) => !isFlightPlanRowComplete(row)).map((row) => formatMawb(row.mawb))
      : [];
    const results: Record<string, unknown>[] = [];

    for (const mawb of targets) {
      try {
        const built = buildFor(lot, mawb, settings);
        const hash = hashPayload([displayForHash(built.display), baseId, RENDER_VERSION]);
        const latest = latestRevision(lot, mawb);
        if (latest && latest.hash === hash) {
          results.push({
            mawb: formatMawb(mawb),
            digits: mawb,
            rev: latest.rev,
            changed: false,
            file: latest.file,
            warnings: built.warnings,
          });
          continue;
        }
        const rendered = await renderMawbPdf(await readBase(baseId), built.display);
        const records = lot.revisions[mawb] ?? [];
        const rev = highestRevision(records) + 1;
        const file = revisionFileName(mawb, rev);
        await savePdf(id, file, rendered.bytes);
        records.push({
          rev,
          createdAt: new Date().toISOString(),
          base: baseId,
          hash,
          file,
          ...(built.templateId ? { templateId: built.templateId } : {}),
          settingsVersion: settings.version,
        });
        lot.revisions[mawb] = records;
        results.push({
          mawb: formatMawb(mawb),
          digits: mawb,
          rev,
          changed: true,
          file,
          warnings: [
            ...built.warnings,
            ...(rendered.overflow.length
              ? [`文字超出框線：${rendered.overflow.join(', ')}`]
              : []),
          ],
        });
      } catch (error) {
        results.push({ mawb: formatMawb(mawb), digits: mawb, error: (error as Error).message });
      }
    }

    lot.updatedAt = new Date().toISOString();
    await writeLot(lot);
    return { results, skipped };
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

app.patch('/api/lots/:id/mawbs/:mawb/revisions/:rev', async (request, reply) => {
  const { id, mawb, rev } = request.params as { id: string; mawb: string; rev: string };
  const { voided } = (request.body ?? {}) as { voided?: boolean };
  try {
    const lot = await readLot(id);
    const records = lot.revisions[mawb] ?? [];
    const record = records.find((item) => item.rev === Number(rev));
    if (!record) return reply.code(404).send({ error: '找不到這個版本' });
    if (voided === false) {
      delete record.voidedAt;
    } else {
      record.voidedAt = new Date().toISOString();
    }
    lot.updatedAt = new Date().toISOString();
    await writeLot(lot);
    return { revisions: records, activeRev: latestRevision(lot, mawb)?.rev ?? 0 };
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

app.get('/api/lots/:id/pdf/:mawb/:rev', async (request, reply) => {
  const { id, mawb, rev } = request.params as { id: string; mawb: string; rev: string };
  const { download } = request.query as { download?: string };
  try {
    const lot = await readLot(id);
    const record = (lot.revisions[mawb] ?? []).find((item) => item.rev === Number(rev));
    if (!record) return reply.code(404).send({ error: '找不到這個版本' });
    const bytes = await readPdf(id, record.file);
    const disposition = download === '1' ? 'attachment' : 'inline';
    reply.header('Content-Disposition', `${disposition}; filename="${record.file}"`);
    return reply.type('application/pdf').send(Buffer.from(bytes));
  } catch (error) {
    return reply.code(404).send({ error: (error as Error).message });
  }
});

app.get('/api/lots/:id/zip', async (request, reply) => {
  const { id } = request.params as { id: string };
  try {
    const lot = await readLot(id);
    const archive = archiver('zip', { zlib: { level: 9 } });
    const lines = ['MAWB,DEST,REV,FILE'];

    for (const row of lot.rows) {
      const revision = latestRevision(lot, row.mawb);
      if (!revision) continue;
      archive.file(dataPath('lots', id, 'pdf', revision.file), { name: revision.file });
      lines.push(`${formatMawb(row.mawb)},${row.destination},${revision.rev},${revision.file}`);
    }
    archive.append(`${lines.join('\n')}\n`, { name: 'manifest.csv' });
    reply.type('application/zip');
    reply.header(
      'Content-Disposition',
      `attachment; filename="${zipFileName(lot)}"`,
    );
    void archive.finalize();
    return reply.send(archive);
  } catch (error) {
    return reply.code(400).send({ error: (error as Error).message });
  }
});

const distPath = join(process.cwd(), 'dist');
const hasDist = await stat(distPath)
  .then(() => true)
  .catch(() => false);
if (hasDist) {
  await app.register(fastifyStatic, { root: distPath });
  app.setNotFoundHandler((request, reply) => {
    if (request.url.startsWith('/api')) return reply.code(404).send({ error: 'not found' });
    return reply.sendFile('index.html');
  });
}

await ensureDataDirs();
const port = Number(process.env.PORT ?? 8080);
await app.listen({ port, host: process.env.HOST ?? '0.0.0.0' });
app.log.info(`MAWB app ready on http://localhost:${port}`);

