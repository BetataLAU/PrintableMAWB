/**
 * Reads/writes `data/settings.json` (atomic writes + a small history for undo).
 * The first read falls back to the factory seed so the app works out of the box.
 */

import { mkdir, readFile, readdir, rename, stat, unlink, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { migrateSettings } from '../shared/settings/migrate';
import { seedSettings } from '../shared/settings/seed';
import type { Settings } from '../shared/settings/types';
import { validateSettings } from '../shared/settings/validate';
import { dataPath } from './storage';

const SETTINGS_FILE = 'settings.json';
const HISTORY_DIR = 'settings-history';
const HISTORY_LIMIT = 20;

interface LoadedSettings {
  settings: Settings;
  /** True when no settings.json exists yet (factory defaults are in use). */
  seeded: boolean;
  mtimeMs: number | null;
}

let cache: LoadedSettings | null = null;

export class SettingsValidationError extends Error {
  constructor(
    readonly errors: string[],
    readonly warnings: string[],
  ) {
    super('設定有誤');
    this.name = 'SettingsValidationError';
  }
}

export class SettingsConflictError extends Error {
  constructor(readonly currentVersion: number) {
    super('設定已被其他人修改，請重新載入後再儲存。');
    this.name = 'SettingsConflictError';
  }
}

async function writeAtomic(path: string, data: string): Promise<void> {
  const temporary = `${path}.tmp`;
  await writeFile(temporary, data);
  await rename(temporary, path);
}

async function readStored(): Promise<{ settings: Settings; mtimeMs: number } | null> {
  const path = dataPath(SETTINGS_FILE);
  const info = await stat(path).catch(() => null);
  if (!info) return null;
  const raw = await readFile(path, 'utf8');
  return { settings: JSON.parse(raw) as Settings, mtimeMs: info.mtimeMs };
}

export async function loadSettings(): Promise<LoadedSettings> {
  const stored = await readStored();
  if (!stored) {
    cache = null;
    return { settings: seedSettings(), seeded: true, mtimeMs: null };
  }
  if (cache && cache.mtimeMs === stored.mtimeMs) return cache;
  cache = { settings: migrateSettings(stored.settings), seeded: false, mtimeMs: stored.mtimeMs };
  return cache;
}

async function archiveCurrent(path: string): Promise<void> {
  const info = await stat(path).catch(() => null);
  if (!info) return;
  const dir = dataPath(HISTORY_DIR);
  await mkdir(dir, { recursive: true });
  const stamp = new Date().toISOString().replace(/[:.]/gu, '-');
  await writeAtomic(join(dir, `settings-${stamp}.json`), await readFile(path, 'utf8'));
  const files = (await readdir(dir)).filter((file) => file.endsWith('.json')).sort();
  for (const stale of files.slice(0, Math.max(0, files.length - HISTORY_LIMIT))) {
    await unlink(join(dir, stale)).catch(() => undefined);
  }
}

async function persist(settings: Settings): Promise<Settings> {
  const path = dataPath(SETTINGS_FILE);
  await archiveCurrent(path);
  await writeAtomic(path, JSON.stringify(settings, null, 2));
  cache = null;
  return settings;
}

export interface SaveSettingsOptions {
  /** Version the client loaded; a mismatch means someone else saved first. */
  baseVersion?: number;
}

export async function saveSettings(
  input: unknown,
  options: SaveSettingsOptions = {},
): Promise<Settings> {
  const current = await loadSettings();
  if (options.baseVersion !== undefined && options.baseVersion !== current.settings.version) {
    throw new SettingsConflictError(current.settings.version);
  }
  const validation = validateSettings(input);
  if (validation.errors.length > 0) {
    throw new SettingsValidationError(validation.errors, validation.warnings);
  }
  const incoming = migrateSettings(input);
  return persist({
    ...incoming,
    version: current.settings.version + 1,
    updatedAt: new Date().toISOString(),
  });
}

/** Restores every section from the factory seed (keeps the version increasing). */
export async function resetSettings(baseVersion?: number): Promise<Settings> {
  const current = await loadSettings();
  if (baseVersion !== undefined && baseVersion !== current.settings.version) {
    throw new SettingsConflictError(current.settings.version);
  }
  return persist({ ...seedSettings(), version: current.settings.version + 1 });
}
