/** Thin typed wrapper around the REST API. */

import type { FlightField } from '../shared/flightFields';
import type { DeriveResult } from '../shared/settings/derive';
import type { TemplateMatch } from '../shared/settings/search';
import type { Settings } from '../shared/settings/types';
import type { TactCityRow } from '../shared/tact/parse';

export type { DeriveResult, Settings, TemplateMatch };

export interface SettingsMeta {
  version: number;
  updatedAt: string;
  seeded: boolean;
}

export interface SettingsResponse {
  settings: Settings;
  meta: SettingsMeta;
}

export interface DeriveApplyResponse {
  settings: Settings;
  created: {
    airlines: string[];
    carriers: string[];
    templates: string[];
    profiles: string[];
    destinations: string[];
  };
  result: DeriveResult;
  assigned: number;
  meta: SettingsMeta;
}

/** One section of CHANGELOG.md (`## title` + bullet items). */
export interface ChangelogEntry {
  title: string;
  items: string[];
}

export interface FlightColumn {
  index: number;
  letter: string;
  text: string;
}

export interface FlightPreviewRow {
  rowNumber: number;
  cells: string[];
}

/** Read-only sheet preview returned by /api/flight-plan/inspect. */
export interface FlightInspection {
  fileName: string;
  sheetName: string;
  headerRow: number;
  dataStartRow: number;
  columns: FlightColumn[];
  preview: FlightPreviewRow[];
  mapping: Partial<Record<FlightField, number>>;
  /** True when the preview comes from a workbook rebuilt from the stored rows. */
  rebuilt?: boolean;
}

export interface ApiErrorPayload {
  error?: string;
  needMapping?: boolean;
  inspect?: FlightInspection;
  /** Settings validation errors (PUT /api/settings). */
  errors?: string[];
  warnings?: string[];
  /** Sent with HTTP 409 when someone else saved first. */
  currentVersion?: number;
}

/** Keeps the structured error body so the import screen can show a mapping form. */
export class ApiError extends Error {
  readonly details: ApiErrorPayload;

  constructor(message: string, details: ApiErrorPayload) {
    super(message);
    this.name = 'ApiError';
    this.details = details;
  }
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

export interface LotRow {
  mawb: string;
  digits: string;
  destination: string;
  pieces: number;
  grossWeight: number;
  cbm: number;
  hasListing: boolean;
  hasOverrides: boolean;
  /** False when the flight plan row has no parties/pieces/weight yet. */
  complete: boolean;
  /** Flight plan fields still empty (Shipper, Consignee, 件數, 毛重). */
  missing: string[];
  rev: number;
  generatedAt: string | null;
}

/** A MAWB with stored versions that is no longer in the current flight plan. */
export interface OrphanMawb {
  mawb: string;
  digits: string;
  rev: number;
  hasOverrides: boolean;
}

export interface LotDetail {
  id: string;
  label: string;
  flightNo: string;
  flightDate: string;
  destinations: string[];
  rows: LotRow[];
  orphans: OrphanMawb[];
  warnings?: string[];
  inspect?: FlightInspection;
  /** Template chosen per airline prefix. */
  profiles?: Record<string, string>;
  /** Template overrides per MAWB digits. */
  mawbProfiles?: Record<string, string>;
  settingsVersion?: number | null;
}

export interface Revision {
  rev: number;
  createdAt: string;
  base: string;
  file: string;
  voidedAt?: string;
}

export interface MawbDetail {
  display: Record<string, string>;
  warnings: string[];
  revisions: Revision[];
  overrides: Record<string, string>;
  /** Template that produced the display (null = legacy fallback). */
  templateId?: string | null;
}

export interface GenerateResult {
  mawb: string;
  digits?: string;
  rev?: number;
  changed?: boolean;
  file?: string;
  error?: string;
  warnings?: string[];
}

const pdfUrl = (id: string, mawb: string, rev: number): string =>
  `/api/lots/${id}/pdf/${mawb}/${rev}`;

async function request<T>(url: string, init?: RequestInit): Promise<T> {
  const response = await fetch(url, init);
  if (!response.ok) {
    const body = (await response.json().catch(() => ({}))) as ApiErrorPayload;
    throw new ApiError(body.error ?? `${response.status} ${response.statusText}`, body);
  }
  return (await response.json()) as T;
}

export const api = {
  listLots: () => request<{ lots: LotSummary[] }>('/api/lots').then((data) => data.lots),

  listBases: () => request<{ bases: { id: string; file: string }[] }>('/api/bases'),

  changelog: () =>
    request<{ latest: string | null; entries: ChangelogEntry[] }>('/api/changelog'),

  uploadLot: async (
    flightPlan: File,
    listing: File | null,
    options: {
      mapping?: Partial<Record<FlightField, number>>;
      dataStartRow?: number;
    } = {},
  ): Promise<LotDetail> => {
    const form = new FormData();
    form.append('flightPlan', flightPlan);
    if (listing) form.append('listing', listing);
    if (options.mapping && Object.keys(options.mapping).length > 0) {
      form.append('mapping', JSON.stringify(options.mapping));
    }
    if (options.dataStartRow) form.append('dataStartRow', String(options.dataStartRow));
    return request<LotDetail>('/api/lots', { method: 'POST', body: form });
  },

  inspectFlightPlan: async (
    flightPlan: File,
    options: {
      mapping?: Partial<Record<FlightField, number>>;
      dataStartRow?: number;
    } = {},
  ): Promise<FlightInspection> => {
    const form = new FormData();
    form.append('flightPlan', flightPlan);
    if (options.mapping && Object.keys(options.mapping).length > 0) {
      form.append('mapping', JSON.stringify(options.mapping));
    }
    if (options.dataStartRow) form.append('dataStartRow', String(options.dataStartRow));
    const data = await request<{ inspect: FlightInspection }>('/api/flight-plan/inspect', {
      method: 'POST',
      body: form,
    });
    return data.inspect;
  },

  getLot: (id: string) => request<LotDetail>(`/api/lots/${id}`),

  /** Re-reads the workbook stored with an existing LOT (no file upload needed). */
  inspectLotFlightPlan: async (
    id: string,
    options: {
      mapping?: Partial<Record<FlightField, number>>;
      dataStartRow?: number;
    } = {},
  ): Promise<FlightInspection> => {
    const data = await request<{ inspect: FlightInspection }>(
      `/api/lots/${id}/flight-plan/inspect`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(options),
      },
    );
    return data.inspect;
  },

  /** Applies a new field mapping to the workbook stored with an existing LOT. */
  remapLot: (
    id: string,
    options: {
      mapping?: Partial<Record<FlightField, number>>;
      dataStartRow?: number;
    } = {},
  ): Promise<LotDetail> =>
    request<LotDetail>(`/api/lots/${id}/remap`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(options),
    }),

  getMawb: (id: string, mawb: string) => request<MawbDetail>(`/api/lots/${id}/mawbs/${mawb}`),

  saveMawb: (id: string, mawb: string, patch: Record<string, string>) =>
    request<{ display: Record<string, string> }>(`/api/lots/${id}/mawbs/${mawb}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(patch),
    }),

  resetMawb: (id: string, mawb: string) =>
    request<{ display: Record<string, string> }>(`/api/lots/${id}/mawbs/${mawb}`, {
      method: 'DELETE',
    }),

  voidRevision: (id: string, mawb: string, rev: number, voided: boolean) =>
    request<{ revisions: Revision[]; activeRev: number }>(
      `/api/lots/${id}/mawbs/${mawb}/revisions/${rev}`,
      {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ voided }),
      },
    ),

  preview: async (
    id: string,
    mawb: string,
    base: string,
    display: Record<string, string>,
  ): Promise<Blob> => {
    const response = await fetch(`/api/lots/${id}/preview`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ mawb, base, display }),
    });
    if (!response.ok) {
      const body = (await response.json().catch(() => ({}))) as { error?: string };
      throw new Error(body.error ?? '預覽失敗');
    }
    return response.blob();
  },

  generate: (id: string, mawbs: string[], base: string) =>
    request<{ results: GenerateResult[] }>(`/api/lots/${id}/generate`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ mawbs, base }),
    }).then((data) => data.results),

  pdfUrl,

  downloadUrl: (id: string, mawb: string, rev: number) => `${pdfUrl(id, mawb, rev)}?download=1`,

  zipUrl: (id: string) => `/api/lots/${id}/zip`,

  settings: () => request<SettingsResponse>('/api/settings'),

  saveSettings: (settings: Settings, baseVersion: number) =>
    request<SettingsResponse>('/api/settings', {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ settings, baseVersion }),
    }),

  resetSettings: (baseVersion: number) =>
    request<SettingsResponse>('/api/settings/reset', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ baseVersion }),
    }),

  importSettings: (settings: unknown) =>
    request<SettingsResponse>('/api/settings/import', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ settings }),
    }),

  settingsExportUrl: '/api/settings/export',

  /** Parses TACT rate-book PDFs into cities (nothing is saved). */
  importTact: async (files: File[]): Promise<TactCityRow[]> => {
    const form = new FormData();
    for (const file of files) form.append('tactPdf', file);
    const data = await request<{ cities: TactCityRow[] }>('/api/settings/tact-import', {
      method: 'POST',
      body: form,
    });
    return data.cities;
  },

  searchTemplates: (query: string) =>
    request<{ templates: TemplateMatch[] }>(`/api/templates?q=${encodeURIComponent(query)}`).then(
      (data) => data.templates,
    ),

  deriveSettings: () =>
    request<{ result: DeriveResult; meta: SettingsMeta }>('/api/settings/derive', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: '{}',
    }),

  applyDerive: (assignLots: boolean, baseVersion: number) =>
    request<DeriveApplyResponse>('/api/settings/derive/apply', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ assignLots, baseVersion }),
    }),

  setLotProfile: (id: string, prefix: string, templateId: string) =>
    request<LotDetail>(`/api/lots/${id}/profiles`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ prefix, templateId }),
    }),

  setMawbProfile: (id: string, mawb: string, templateId: string) =>
    request<MawbDetail>(`/api/lots/${id}/mawbs/${mawb}/profile`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ templateId }),
    }),
};
