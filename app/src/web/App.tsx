import { useCallback, useEffect, useId, useMemo, useState, type DragEvent, type FormEvent, type PointerEvent as ReactPointerEvent } from 'react';
import { clampColumnWidth, DEFAULT_COLUMN_WIDTH, previewTableWidth, widthFor } from '../shared/columnWidths';
import { encodingWarnings } from '../shared/encoding';
import { FIELD_LABELS } from '../shared/fieldLabels';
import { EXCEL_ACCEPT, isExcelFileName } from '../shared/files';
import { FLIGHT_FIELD_LABELS, FLIGHT_FIELD_TAGS, FLIGHT_FIELDS, type FlightField } from '../shared/flightFields';
import { findColumnForField } from '../shared/headers';
import { matchesLotQuery } from '../shared/search';
import { templateTitle } from '../shared/settings/search';
import type { Settings } from '../shared/settings/types';
import { ApiError, api, type ChangelogEntry, type FlightInspection, type GenerateResult, type LotDetail, type LotRow, type LotSummary, type MawbDetail } from './api';
import { Highlight } from './Highlight';
import { SettingsPage } from './settings/SettingsPage';

type Draft = Record<string, string>;
type FieldKey = keyof typeof FIELD_LABELS;

const CHANGELOG_SEEN_KEY = 'mawb-seen-changelog';
const COLUMN_WIDTHS_KEY = 'mawb-preview-column-widths';
/** Sticky row-number column of the mapping preview. */
const ROW_NUMBER_WIDTH = 44;

/** localStorage can throw in private mode; the badge then simply stays visible. */
function readSeenChangelog(): string {
  try {
    return localStorage.getItem(CHANGELOG_SEEN_KEY) ?? '';
  } catch {
    return '';
  }
}

function markChangelogSeen(title: string): void {
  try {
    localStorage.setItem(CHANGELOG_SEEN_KEY, title);
  } catch {
    // Ignore: storage is optional for this badge.
  }
}

/** Column widths the user dragged, keyed by Excel column letter. */
function readColumnWidths(): Record<string, number> {
  try {
    const raw = localStorage.getItem(COLUMN_WIDTHS_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, unknown>;
    return Object.fromEntries(
      Object.entries(parsed).filter((entry): entry is [string, number] => typeof entry[1] === 'number'),
    );
  } catch {
    return {};
  }
}

function persistColumnWidths(widths: Record<string, number>): void {
  try {
    localStorage.setItem(COLUMN_WIDTHS_KEY, JSON.stringify(widths));
  } catch {
    // Ignore: resizing still works for this session.
  }
}

/** MAWBs per generate request: small enough to show progress, large enough to stay quick. */
const GENERATE_CHUNK = 5;

const GROUPS: { title: string; keys: FieldKey[] }[] = [
  {
    title: '提單號 / 標頭',
    keys: [
      'prefix',
      'originTop',
      'suffixTop',
      'prefixTopRight',
      'suffixTopRight',
      'prefixBottom',
      'suffixBottom',
    ],
  },
  {
    title: 'Shipper / Consignee',
    keys: ['shipper', 'consignee', 'notify'],
  },
  {
    title: '承運人',
    keys: ['carrierName', 'issuingCarrier', 'iataCode', 'prepaidStatement'],
  },
  {
    title: '航線 / 費用條件',
    keys: [
      'originCity',
      'destCode',
      'carrierCode',
      'destName',
      'flightNo',
      'flightDate',
      'currency',
      'wtPpd',
      'otherPpd',
      'nvd',
      'declaredValue',
      'insurance',
    ],
  },
  {
    title: '貨物 / Handling',
    keys: [
      'handling',
      'pieces',
      'grossWeight',
      'rateClass',
      'chargeableWeight',
      'rate',
      'freightTotal',
      'commodity',
      'tsStatement',
      'slac',
      'loadingHeading',
      'loading',
      'chargeStatement',
    ],
  },
  {
    title: '其他費用 / 簽章',
    keys: [
      'agent1Label',
      'agent1Amount',
      'agent2Label',
      'agent2Amount',
      'agent3Label',
      'agent3Amount',
      'carrier1Label',
      'carrier1Amount',
      'carrier2Label',
      'carrier2Amount',
      'carrier3Label',
      'carrier3Amount',
      'freightage',
      'totalOther',
      'totalPrepaid',
      'signatureName',
      'signatureCompany',
      'executedDate',
      'executedPlace',
      'raCode',
    ],
  },
];

function formatTimestamp(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return iso;
  return date.toLocaleString('zh-TW', {
    hour12: false,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
  });
}

function revisionLabel(rev: number): string {
  return `+${String(rev).padStart(3, '0')}`;
}

interface FileDropProps {
  label: string;
  hint?: string;
  file: File | null;
  onChange: (file: File | null) => void;
  onReject: (message: string) => void;
}

/** Drop zone that also works as a normal click-to-choose file field. */
function FileDrop({ label, hint, file, onChange, onReject }: FileDropProps): JSX.Element {
  const inputId = useId();
  const [dragging, setDragging] = useState(false);

  const acceptFiles = (files: FileList | null): void => {
    const candidate = files?.[0];
    if (!candidate) return;
    if (!isExcelFileName(candidate.name)) {
      onReject(`${label} 只接受 .xlsx / .xls 檔案。`);
      return;
    }
    onChange(candidate);
  };

  return (
    <div
      className={dragging ? 'dropzone dragging' : 'dropzone'}
      onDragOver={(event) => {
        event.preventDefault();
        event.dataTransfer.dropEffect = 'copy';
        setDragging(true);
      }}
      onDragLeave={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget as Node)) setDragging(false);
      }}
      onDrop={(event) => {
        event.preventDefault();
        setDragging(false);
        acceptFiles(event.dataTransfer.files);
      }}
    >
      <input
        id={inputId}
        type="file"
        accept={EXCEL_ACCEPT}
        onChange={(event) => {
          acceptFiles(event.target.files);
          event.target.value = '';
        }}
      />
      <label htmlFor={inputId}>
        <strong>{label}</strong>
        <span>{file ? file.name : '拖放檔案到這裡，或點擊選擇'}</span>
        {hint && <small>{hint}</small>}
      </label>
      {file && (
        <button type="button" className="link dropzone-clear" onClick={() => onChange(null)}>
          清除
        </button>
      )}
    </div>
  );
}

interface ColumnResizerProps {
  width: number;
  onResize: (width: number) => void;
}

/** Header edge handle: drag to resize, double-click to restore the default width. */
function ColumnResizer({ width, onResize }: ColumnResizerProps): JSX.Element {
  const startDrag = (event: ReactPointerEvent<HTMLSpanElement>): void => {
    event.preventDefault();
    event.stopPropagation();
    const originX = event.clientX;
    const originWidth = width;
    const move = (moveEvent: PointerEvent): void =>
      onResize(clampColumnWidth(originWidth + moveEvent.clientX - originX));
    const finish = (): void => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', finish);
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', finish);
  };

  return (
    <span
      className="column-resizer"
      role="separator"
      aria-orientation="vertical"
      title="拖曳調整欄寬，雙擊恢復預設"
      onPointerDown={startDrag}
      onDoubleClick={() => onResize(DEFAULT_COLUMN_WIDTH)}
    />
  );
}

/** Keeps only the columns that were detected, so the selects start pre-filled. */
function numericMapping(
  columns: Record<string, number | null>,
): Partial<Record<FlightField, number>> {
  const mapping: Partial<Record<FlightField, number>> = {};
  for (const field of FLIGHT_FIELDS) {
    const index = columns[field];
    if (typeof index === 'number') mapping[field] = index;
  }
  return mapping;
}

export default function App(): JSX.Element {
  const [bases, setBases] = useState<string[]>([]);
  const [base, setBase] = useState('CNEE_ORANGE');
  const [lots, setLots] = useState<LotSummary[]>([]);
  const [lot, setLot] = useState<LotDetail | null>(null);
  const [detail, setDetail] = useState<MawbDetail | null>(null);
  const [draft, setDraft] = useState<Draft>({});
  const [openDigits, setOpenDigits] = useState<string | null>(null);
  const [selected, setSelected] = useState<string[]>([]);
  const [lotQuery, setLotQuery] = useState('');
  const [flightFile, setFlightFile] = useState<File | null>(null);
  const [listingFile, setListingFile] = useState<File | null>(null);
  const [mapping, setMapping] = useState<Partial<Record<FlightField, number>>>({});
  const [inspection, setInspection] = useState<FlightInspection | null>(null);
  const [mappingOpen, setMappingOpen] = useState(false);
  const [dataStartInput, setDataStartInput] = useState('2');
  const [previewUrl, setPreviewUrl] = useState<string | null>(null);
  const [results, setResults] = useState<GenerateResult[] | null>(null);
  const [skipped, setSkipped] = useState<LotRow[]>([]);
  const [changelog, setChangelog] = useState<ChangelogEntry[]>([]);
  const [changelogOpen, setChangelogOpen] = useState(false);
  const [changelogUnseen, setChangelogUnseen] = useState(false);
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);
  const [columnWidths, setColumnWidths] = useState<Record<string, number>>(readColumnWidths);
  /** Whether the open preview belongs to an upload or to a LOT recalled from the list. */
  const [inspectionFrom, setInspectionFrom] = useState<'upload' | 'lot'>('upload');
  /** Feedback for "double-click an unassigned tag to auto-detect its column". */
  const [mappingNote, setMappingNote] = useState<string | null>(null);
  /** Template settings (labels + pickers). */
  const [settings, setSettings] = useState<Settings | null>(null);
  const [view, setView] = useState<'main' | 'settings'>(() =>
    window.location.hash === '#/settings' ? 'settings' : 'main',
  );

  useEffect(() => {
    void api
      .settings()
      .then((data) => setSettings(data.settings))
      .catch(() => undefined);
  }, []);

  useEffect(() => {
    const sync = (): void => setView(window.location.hash === '#/settings' ? 'settings' : 'main');
    window.addEventListener('hashchange', sync);
    return () => window.removeEventListener('hashchange', sync);
  }, []);

  const openSettings = (): void => {
    window.location.hash = '#/settings';
  };

  const closeSettings = (): void => {
    window.location.hash = '';
  };

  useEffect(() => {
    persistColumnWidths(columnWidths);
  }, [columnWidths]);

  const refreshLots = useCallback(async () => {
    setLots(await api.listLots());
  }, []);

  const openLot = useCallback(async (id: string, showPreview = true) => {
    setBusy(true);
    setError(null);
    try {
      const loaded = await api.getLot(id);
      setLot(loaded);
      setDetail(null);
      setDraft({});
      setOpenDigits(null);
      setSelected([]);
      setResults(null);
      setSkipped([]);
      setProgress(null);
      setPreviewUrl((current) => {
        if (current) URL.revokeObjectURL(current);
        return null;
      });
      if (showPreview) {
        if (loaded.inspect) {
          setInspection(loaded.inspect);
          setMapping(loaded.inspect.mapping);
          setDataStartInput(String(loaded.inspect.dataStartRow));
          setInspectionFrom('lot');
          setMappingNote(null);
          setMappingOpen(true);
        } else {
          setInspection(null);
          setMapping({});
          setMappingOpen(false);
          setNotice('讀不到這個 LOT 的欄位預覽，請用「新增 / 更新 LOT」重新匯入一次。');
        }
      }
    } catch (caught) {
      setError((caught as Error).message);
    } finally {
      setBusy(false);
    }
  }, []);

  useEffect(() => {
    void refreshLots().catch((caught: Error) => setError(caught.message));
    void api
      .listBases()
      .then((data) => {
        setBases(data.bases.map((item) => item.id));
        if (data.bases[0]) setBase(data.bases[0].id);
      })
      .catch((caught: Error) => setError(caught.message));
    void api
      .changelog()
      .then((data) => {
        setChangelog(data.entries);
        setChangelogUnseen(Boolean(data.latest) && data.latest !== readSeenChangelog());
      })
      .catch(() => undefined);
  }, [refreshLots]);

  useEffect(() => {
    if (!changelogOpen) return undefined;
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') setChangelogOpen(false);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [changelogOpen]);


  const submitUpload = async (
    options: {
      mapping?: Partial<Record<FlightField, number>>;
      dataStartRow?: number;
    } = {},
  ): Promise<void> => {
    if (!flightFile) return;
    setBusy(true);
    setError(null);
    setNotice(null);
    try {
      const created = await api.uploadLot(flightFile, listingFile, options);
      await refreshLots();
      await openLot(created.id, false);
      setInspection(null);
      setMapping({});
      const missingColumns = created.warnings?.some((warning) =>
        warning.startsWith('以下欄位未對應'),
      );
      if (missingColumns && created.inspect) {
        setInspection(created.inspect);
        setMapping(created.inspect.mapping);
        setDataStartInput(String(created.inspect.dataStartRow));
        setInspectionFrom('upload');
        setMappingNote(null);
        setMappingOpen(true);
      } else {
        setMappingOpen(false);
      }
      setNotice(
        `LOT ${created.label}：${created.rows.length} 張 MAWB${
          created.warnings?.length ? `（${created.warnings.join('；')}）` : ''
        }${missingColumns ? ' — 可按「定義欄位」調整後重新匯入。' : ''}`,
      );
    } catch (caught) {
      if (caught instanceof ApiError && caught.details.needMapping && caught.details.inspect) {
        setInspection(caught.details.inspect);
        setMapping(caught.details.inspect.mapping);
        setDataStartInput(String(caught.details.inspect.dataStartRow));
        setInspectionFrom('upload');
        setMappingNote(null);
        setMappingOpen(true);
      }
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const upload = (event: FormEvent): void => {
    event.preventDefault();
    void submitUpload();
  };

  const assignField = (field: FlightField, column: number): void => {
    setMapping((current) => {
      const next = { ...current };
      for (const key of FLIGHT_FIELDS) {
        if (next[key] === column) delete next[key];
      }
      next[field] = column;
      return next;
    });
  };

  const unassignField = (field: FlightField): void => {
    setMapping((current) => {
      const next = { ...current };
      delete next[field];
      return next;
    });
  };

  /** Double-click on an unassigned tag: find the column whose header matches. */
  const autoAssignField = (field: FlightField): void => {
    if (!inspection) return;
    const column = findColumnForField(field, inspection.columns, mapping);
    if (column === null) {
      setMappingNote(`找不到「${FLIGHT_FIELD_LABELS[field]}」對應的欄位標題，請手動拖曳到正確欄位。`);
      return;
    }
    assignField(field, column);
    const letter = inspection.columns.find((item) => item.index === column)?.letter ?? '';
    setMappingNote(`已自動將「${FLIGHT_FIELD_LABELS[field]}」指派到 ${letter} 欄。`);
  };

  const applyDataStart = async (): Promise<void> => {
    if (!inspection) return;
    const options = { mapping, dataStartRow: Number(dataStartInput) };
    setBusy(true);
    setError(null);
    try {
      const next =
        inspectionFrom === 'lot' && lot
          ? await api.inspectLotFlightPlan(lot.id, options)
          : flightFile
            ? await api.inspectFlightPlan(flightFile, options)
            : null;
      if (!next) return;
      setInspection(next);
      setMapping(next.mapping);
      setDataStartInput(String(next.dataStartRow));
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  /** Re-reads the recalled LOT with the current mapping (no file upload needed). */
  const remapLot = async (): Promise<void> => {
    if (!lot) return;
    setBusy(true);
    setError(null);
    setNotice(null);
    try {
      const updated = await api.remapLot(lot.id, {
        mapping,
        dataStartRow: Number(dataStartInput),
      });
      setLot(updated);
      if (updated.inspect) {
        setInspection(updated.inspect);
        setMapping(updated.inspect.mapping);
        setDataStartInput(String(updated.inspect.dataStartRow));
      }
      if (openDigits && !updated.rows.some((row) => row.digits === openDigits)) {
        setOpenDigits(null);
        setDetail(null);
        setDraft({});
      }
      await refreshLots();
      setMappingOpen(false);
      setNotice(
        `已套用欄位定義：${updated.rows.length} 張 MAWB${
          updated.warnings?.length ? `（${updated.warnings.join('；')}）` : ''
        }`,
      );
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const applyInspection = async (): Promise<void> => {
    if (inspectionFrom === 'lot' && lot) {
      await remapLot();
      return;
    }
    await submitUpload({ mapping, dataStartRow: Number(dataStartInput) });
  };

  const lotPrefixes = useMemo(
    () => (lot ? [...new Set(lot.rows.map((row) => row.digits.slice(0, 3)))].sort() : []),
    [lot],
  );

  const templatesForPrefix = (prefix: string) =>
    Object.values(settings?.templates ?? {})
      .filter((template) => template.prefix === prefix && template.enabled)
      .sort((a, b) => (a.shortName || a.label).localeCompare(b.shortName || b.label));

  const templateForPrefix = (prefix: string): string =>
    lot?.profiles?.[prefix] ??
    settings?.airlines[prefix]?.defaultTemplate ??
    templatesForPrefix(prefix)[0]?.id ??
    '';

  const templateLabelFor = (templateId: string | null | undefined): string => {
    const template = templateId ? settings?.templates[templateId] : null;
    if (!template) return '未指定';
    return templateTitle(
      template,
      settings?.airlines[template.prefix] ?? null,
      settings?.issuingCarriers[template.issuingCarrier] ?? null,
    );
  };

  const changeLotProfile = async (prefix: string, templateId: string): Promise<void> => {
    if (!lot) return;
    setBusy(true);
    setError(null);
    try {
      const updated = await api.setLotProfile(lot.id, prefix, templateId);
      setLot(updated);
      setDetail(null);
      setDraft({});
      setOpenDigits(null);
      setNotice(
        `已將 ${prefix} 的模板改為「${templateLabelFor(templateId)}」；重新產生會建立新版本。`,
      );
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const changeMawbProfile = async (templateId: string): Promise<void> => {
    if (!lot || !openDigits) return;
    setBusy(true);
    setError(null);
    try {
      const updated = await api.setMawbProfile(lot.id, openDigits, templateId);
      setDetail(updated);
      setDraft(updated.display);
      setLot(await api.getLot(lot.id));
      setNotice(
        templateId
          ? `這張 MAWB 已改用「${templateLabelFor(templateId)}」。`
          : '這張 MAWB 已改回跟隨 LOT 模板。',
      );
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const openMawb = async (digits: string): Promise<void> => {
    if (!lot) return;
    setBusy(true);
    setError(null);
    try {
      const data = await api.getMawb(lot.id, digits);
      setDetail(data);
      setDraft(data.display);
      setOpenDigits(digits);
      setPreviewUrl((current) => {
        if (current) URL.revokeObjectURL(current);
        return null;
      });
    } catch (caught) {
      setError((caught as Error).message);
    } finally {
      setBusy(false);
    }
  };

  const save = async (): Promise<void> => {
    if (!lot || !openDigits) return;
    setBusy(true);
    setError(null);
    try {
      const result = await api.saveMawb(lot.id, openDigits, draft);
      setDraft(result.display);
      setNotice('已儲存草稿；下次產生時會 +1 版本。');
      await refreshLots();
      setLot(await api.getLot(lot.id));
      setDetail(await api.getMawb(lot.id, openDigits));
    } catch (caught) {
      setError((caught as Error).message);
    } finally {
      setBusy(false);
    }
  };

  const resetOverrides = async (): Promise<void> => {
    if (!lot || !openDigits) return;
    setBusy(true);
    try {
      const result = await api.resetMawb(lot.id, openDigits);
      setDraft(result.display);
      setDetail(await api.getMawb(lot.id, openDigits));
      setNotice('已還原為規則產生的內容。');
    } catch (caught) {
      setError((caught as Error).message);
    } finally {
      setBusy(false);
    }
  };

  const toggleVoid = async (rev: number, voided: boolean): Promise<void> => {
    if (!lot || !openDigits) return;
    setBusy(true);
    setError(null);
    try {
      await api.voidRevision(lot.id, openDigits, rev, voided);
      setDetail(await api.getMawb(lot.id, openDigits));
      setLot(await api.getLot(lot.id));
      await refreshLots();
      setNotice(
        voided
          ? `已將 ${revisionLabel(rev)} 標記作廢；ZIP 會改用最新有效版本。`
          : `已恢復 ${revisionLabel(rev)}。`,
      );
    } catch (caught) {
      setError((caught as Error).message);
    } finally {
      setBusy(false);
    }
  };

  const preview = async (): Promise<void> => {
    if (!lot || !openDigits) return;
    setBusy(true);
    setError(null);
    try {
      const blob = await api.preview(lot.id, openDigits, base, draft);
      setPreviewUrl((current) => {
        if (current) URL.revokeObjectURL(current);
        return URL.createObjectURL(blob);
      });
    } catch (caught) {
      setError((caught as Error).message);
    } finally {
      setBusy(false);
    }
  };

  const generate = async (targets: string[], skippedRows: LotRow[] = []): Promise<void> => {
    if (!lot || targets.length === 0) return;
    setBusy(true);
    setError(null);
    setNotice(null);
    setResults([]);
    setSkipped(skippedRows);
    setProgress({ done: 0, total: targets.length });

    const collected: GenerateResult[] = [];
    try {
      for (let offset = 0; offset < targets.length; offset += GENERATE_CHUNK) {
        const chunk = targets.slice(offset, offset + GENERATE_CHUNK);
        const partial = await api.generate(lot.id, chunk, base);
        collected.push(...partial);
        setResults([...collected]);
        setProgress({
          done: Math.min(offset + chunk.length, targets.length),
          total: targets.length,
        });
      }

      const created = collected.filter((item) => item.changed);
      const unchanged = collected.filter((item) => item.changed === false);
      const failed = collected.filter((item) => item.error);
      setNotice(
        `產生完成：新增 ${created.length}、未變更 ${unchanged.length}、失敗 ${failed.length}` +
          (skippedRows.length ? `；已跳過 ${skippedRows.length} 張資料不完整的 MAWB` : ''),
      );
      await refreshLots();
      setLot(await api.getLot(lot.id));
      if (openDigits) setDetail(await api.getMawb(lot.id, openDigits));
    } catch (caught) {
      setError((caught as Error).message);
    } finally {
      setProgress(null);
      setBusy(false);
    }
  };

  const filteredLots = useMemo(
    () => lots.filter((item) => matchesLotQuery(item, lotQuery)),
    [lots, lotQuery],
  );
  const allDigits = useMemo(() => lot?.rows.map((row) => row.digits) ?? [], [lot]);
  const completeDigits = useMemo(
    () => lot?.rows.filter((row) => row.complete).map((row) => row.digits) ?? [],
    [lot],
  );
  const activeVersion = useMemo(
    () =>
      [...(detail?.revisions ?? [])].reverse().find((revision) => !revision.voidedAt) ?? null,
    [detail],
  );
  const batchResults = results ?? [];
  const draftWarnings = useMemo(
    () => [...new Set([...(detail?.warnings ?? []), ...encodingWarnings(draft)])],
    [detail, draft],
  );
  const toggle = (digits: string): void => {
    setSelected((current) =>
      current.includes(digits) ? current.filter((item) => item !== digits) : [...current, digits],
    );
  };

  const openChangelog = (): void => {
    setChangelogOpen(true);
    const latest = changelog[0]?.title;
    if (latest) {
      markChangelogSeen(latest);
      setChangelogUnseen(false);
    }
  };

  const unassignedFields = FLIGHT_FIELDS.filter((field) => mapping[field] === undefined);
  const fieldForColumn = (column: number): FlightField | null =>
    FLIGHT_FIELDS.find((field) => mapping[field] === column) ?? null;
  const previewLetters = inspection?.columns.map((column) => column.letter) ?? [];
  const previewWidth = previewTableWidth(previewLetters, columnWidths, ROW_NUMBER_WIDTH);
  /** Legacy LOTs show a rebuilt A-O sheet; mapping still works on it. */
  const inspectionRebuilt = inspection?.rebuilt === true;
  const resizeColumn = (letter: string, width: number): void =>
    setColumnWidths((current) => ({ ...current, [letter]: clampColumnWidth(width) }));

  const startTagDrag =
    (field: FlightField) =>
    (event: DragEvent<HTMLElement>): void => {
      setMappingNote(null);
      event.dataTransfer.setData('text/plain', field);
      event.dataTransfer.effectAllowed = 'move';
    };

  const dropOnColumn =
    (column: number) =>
    (event: DragEvent<HTMLElement>): void => {
      event.preventDefault();
      const field = event.dataTransfer.getData('text/plain') as FlightField;
      if (FLIGHT_FIELDS.includes(field)) assignField(field, column);
    };

  const dropOnUnassigned = (event: DragEvent<HTMLDivElement>): void => {
    event.preventDefault();
    const field = event.dataTransfer.getData('text/plain') as FlightField;
    if (FLIGHT_FIELDS.includes(field)) unassignField(field);
  };

  if (view === 'settings') {
    return <SettingsPage onClose={closeSettings} onSaved={setSettings} />;
  }

  return (
    <div className="app">
      <header className="topbar">
        <div>
          <h1>MAWB Generator</h1>
          <p className="muted">由航班計劃表 + HC HIN LISTING 產生 PDF，套用在底圖上</p>
        </div>
        <div className="topbar-actions">
          <button type="button" className="changelog-button" onClick={openSettings}>
            ⚙ 設定
          </button>
          <button type="button" className="changelog-button" onClick={openChangelog}>
            更新紀錄
            {changelogUnseen && <span className="dot" aria-label="有新更新" />}
          </button>
          <label>
            底圖
            <select value={base} onChange={(event) => setBase(event.target.value)}>
              {bases.map((id) => (
                <option key={id} value={id}>
                  {id}
                </option>
              ))}
            </select>
          </label>
          {busy && (
            <span className="badge">
              {progress ? `產生中 ${progress.done}/${progress.total}` : '處理中…'}
            </span>
          )}
        </div>
      </header>

      {error && <div className="banner error">{error}</div>}
      {notice && <div className="banner ok">{notice}</div>}

      <div className="layout">
        <aside className="sidebar">
          <form className="card" onSubmit={upload}>
            <h2>新增 / 更新 LOT</h2>
            <FileDrop
              label="航班計劃表 (.xlsx)"
              file={flightFile}
              onChange={(next) => {
                setError(null);
                setInspection(null);
                setMappingOpen(false);
                setFlightFile(next);
              }}
              onReject={setError}
            />
            <FileDrop
              label="HC HIN LISTING (.xlsx，可選)"
              hint="沒有 LISTING 也可以先匯入"
              file={listingFile}
              onChange={(next) => {
                setError(null);
                setListingFile(next);
              }}
              onReject={setError}
            />
            <div className="actions">
              <button type="submit" disabled={!flightFile || busy}>
                匯入
              </button>
              {inspection && (
                <button type="button" disabled={busy} onClick={() => setMappingOpen(true)}>
                  定義欄位
                </button>
              )}
            </div>
            <p className="muted small">
              LOT 以「航班號 + 航班日期」建立，重新匯入會更新來源但保留已產生的版本。
            </p>
          </form>

          <div className="card">
            <h2>LOT 清單</h2>
            <input
              type="search"
              className="search-input"
              value={lotQuery}
              onChange={(event) => setLotQuery(event.target.value)}
              placeholder="搜尋航班 / 日期 / 目的站"
              aria-label="搜尋 LOT"
            />
            {lots.length === 0 && <p className="muted">尚未匯入任何 LOT。</p>}
            {lots.length > 0 && (
              <p className="muted small">
                顯示 {filteredLots.length}/{lots.length}
                {lotQuery ? '（搜尋中）' : ''}
              </p>
            )}
            {lots.length > 0 && filteredLots.length === 0 && (
              <p className="muted">沒有符合「{lotQuery}」的 LOT。</p>
            )}
            <ul className="lots">
              {filteredLots.map((item) => (
                <li key={item.id}>
                  <button
                    type="button"
                    className={item.id === lot?.id ? 'lot active' : 'lot'}
                    onClick={() => void openLot(item.id)}
                  >
                    <strong>
                      <Highlight text={item.label} query={lotQuery} />
                    </strong>
                    <span>
                      <Highlight text={item.destinations.join('/')} query={lotQuery} />
                      {' · '}
                      <Highlight text={item.flightDate} query={lotQuery} />
                      {' · '}
                      {item.generatedCount}/{item.mawbCount} 已生成
                    </span>
                  </button>
                </li>
              ))}
            </ul>
          </div>
        </aside>

        <main className="main">
          {!lot && (
            <div className="card">
              <p className="muted">請先匯入航班計劃表，然後選擇一張 MAWB 開始。</p>
            </div>
          )}

          {lot && (
            <>
              <div className="card">
                <div className="card-head">
                  <div>
                    <h2>{lot.label}</h2>
                    <p className="muted">
                      {lot.flightNo} · {lot.flightDate} · {lot.destinations.join(' / ')} ·{' '}
                      {lot.rows.length} 張 MAWB
                    </p>
                  </div>
                  <div className="actions">
                    <button
                      type="button"
                      onClick={() => void generate(selected)}
                      disabled={busy || selected.length === 0}
                    >
                      產生已選 ({selected.length})
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        void generate(
                          completeDigits,
                          lot.rows.filter((row) => !row.complete),
                        )
                      }
                      disabled={busy || completeDigits.length === 0}
                    >
                      全部產生
                      {completeDigits.length < lot.rows.length
                        ? ` (${completeDigits.length}/${lot.rows.length})`
                        : ''}
                    </button>
                    <a className="button" href={api.zipUrl(lot.id)}>
                      下載 ZIP
                    </a>
                  </div>
                </div>
                {lotPrefixes.length > 0 && (
                  <div className="lot-profiles">
                    <strong>打單模板：</strong>
                    {lotPrefixes.map((prefix) => {
                      const options = templatesForPrefix(prefix);
                      const airline = settings?.airlines[prefix];
                      const current = templateForPrefix(prefix);
                      if (options.length === 0) {
                        return (
                          <span key={prefix} className="muted small">
                            {prefix} 尚未建立模板（可到「⚙ 設定 › 模板」新增）
                          </span>
                        );
                      }
                      return (
                        <label key={prefix} className="lot-profile">
                          <span>
                            {prefix}
                            {airline?.code ? ` (${airline.code})` : ''}
                          </span>
                          <select
                            value={current}
                            disabled={busy}
                            onChange={(event) => void changeLotProfile(prefix, event.target.value)}
                          >
                            {options.map((template) => (
                              <option key={template.id} value={template.id}>
                                {templateTitle(
                                  template,
                                  settings?.airlines[template.prefix] ?? null,
                                  settings?.issuingCarriers[template.issuingCarrier] ?? null,
                                )}
                              </option>
                            ))}
                          </select>
                          <small className="muted">
                            {settings?.templates[current]?.iataCode || '未設 IATA code'}
                            {lot.mawbProfiles &&
                            Object.keys(lot.mawbProfiles).length > 0 &&
                            Object.entries(lot.mawbProfiles).some(([digits]) =>
                              digits.startsWith(prefix),
                            )
                              ? ' · 有單張覆寫'
                              : ''}
                          </small>
                        </label>
                      );
                    })}
                  </div>
                )}
                {lot.rows.some((row) => !row.hasListing) && (
                  <div className="notice-line">
                    {lot.rows.filter((row) => !row.hasListing).length}/{lot.rows.length} 張 MAWB
                    沒有對到 LISTING；件數、重量、ULD 會改用航班表資料。請確認 LISTING
                    是否包含這個航班。
                  </div>
                )}
                <table className="grid">
                  <thead>
                    <tr>
                      <th>
                        <input
                          type="checkbox"
                          checked={selected.length === lot.rows.length && lot.rows.length > 0}
                          onChange={(event) =>
                            setSelected(event.target.checked ? [...allDigits] : [])
                          }
                        />
                      </th>
                      <th>MAWB</th>
                      <th>Dest</th>
                      <th>PCS</th>
                      <th>GW</th>
                      <th>CBM</th>
                      <th>LISTING</th>
                      <th>版本</th>
                      <th>PDF</th>
                    </tr>
                  </thead>
                  <tbody>
                    {lot.rows.map((row) => (
                      <tr key={row.digits} className={row.digits === openDigits ? 'selected' : ''}>
                        <td>
                          <input
                            type="checkbox"
                            checked={selected.includes(row.digits)}
                            onChange={() => toggle(row.digits)}
                          />
                        </td>
                        <td>
                          <button
                            type="button"
                            className="link"
                            onClick={() => void openMawb(row.digits)}
                          >
                            {row.mawb}
                          </button>
                          {!row.complete && <span className="status missing">資料不全</span>}
                        </td>
                        <td>{row.destination}</td>
                        <td>{row.pieces}</td>
                        <td>{row.grossWeight}</td>
                        <td>{row.cbm}</td>
                        <td>{row.hasListing ? '✓' : <span className="status missing">缺</span>}</td>
                        <td>{row.rev ? `+${String(row.rev).padStart(3, '0')}` : '未生成'}</td>
                        <td>
                          {row.rev > 0 && (
                            <a
                              href={api.pdfUrl(lot.id, row.digits, row.rev)}
                              target="_blank"
                              rel="noreferrer"
                            >
                              開啟
                            </a>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
                {lot.orphans.length > 0 && (
                  <div className="notice-line">
                    有 {lot.orphans.length} 張舊 MAWB 不在目前航班表（版本保留、ZIP 不包含）：
                    {lot.orphans.map((orphan, index) => (
                      <span key={orphan.digits}>
                        {index > 0 ? '、' : ''}
                        {orphan.rev > 0 ? (
                          <a
                            href={api.pdfUrl(lot.id, orphan.digits, orphan.rev)}
                            target="_blank"
                            rel="noreferrer"
                          >
                            {orphan.mawb}
                          </a>
                        ) : (
                          orphan.mawb
                        )}
                        {orphan.hasOverrides ? '（有修改）' : ''}
                      </span>
                    ))}
                  </div>
                )}
              </div>

              {(batchResults.length > 0 || skipped.length > 0) && (
                <div className="card">
                  <div className="card-head">
                    <div>
                      <h2>批次結果</h2>
                      <p className="muted">
                        新增 {batchResults.filter((item) => item.changed).length}、未變更{' '}
                        {batchResults.filter((item) => item.changed === false).length}、失敗{' '}
                        {batchResults.filter((item) => item.error).length}
                      </p>
                    </div>
                    <div className="actions">
                      <button
                        type="button"
                        onClick={() => {
                          setResults(null);
                          setSkipped([]);
                        }}
                      >
                        清除
                      </button>
                    </div>
                  </div>
                  <table className="grid">
                    <thead>
                      <tr>
                        <th>MAWB</th>
                        <th>結果</th>
                        <th>版本</th>
                        <th>警告</th>
                        <th>PDF</th>
                      </tr>
                    </thead>
                    <tbody>
                      {batchResults.map((item, index) => (
                        <tr key={`${item.mawb}-${index}`}>
                          <td>{item.mawb}</td>
                          <td>
                            <span
                              className={
                                item.error ? 'status error' : item.changed ? 'status created' : 'status'
                              }
                            >
                              {item.error ? '失敗' : item.changed ? '新增' : '未變更'}
                            </span>
                          </td>
                          <td>{item.rev ? revisionLabel(item.rev) : '—'}</td>
                          <td className="cell-note">
                            {item.error ??
                              (item.warnings?.length ? item.warnings.join('；') : '—')}
                          </td>
                          <td>
                            {!item.error && item.digits && item.rev ? (
                              <a
                                href={api.pdfUrl(lot.id, item.digits, item.rev)}
                                target="_blank"
                                rel="noreferrer"
                              >
                                開啟
                              </a>
                            ) : (
                              '—'
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {skipped.length > 0 && (
                    <div className="skipped">
                      <h3>已跳過（資料不完整）</h3>
                      <table className="grid">
                        <thead>
                          <tr>
                            <th>MAWB</th>
                            <th>Dest</th>
                            <th>缺欄位</th>
                          </tr>
                        </thead>
                        <tbody>
                          {skipped.map((row) => (
                            <tr key={row.digits}>
                              <td>{row.mawb}</td>
                              <td>{row.destination}</td>
                              <td className="cell-note">{row.missing.join('、')}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              )}

              {detail && openDigits && (
                <div className="card editor">
                  <div className="card-head">
                    <div>
                      <h2>編輯 {lot.rows.find((row) => row.digits === openDigits)?.mawb}</h2>
                      <p className="muted">
                        目前版本：
                        {activeVersion
                          ? revisionLabel(activeVersion.rev)
                          : detail.revisions.length
                            ? '全部版本已作廢'
                            : '尚未產生'}
                        {Object.keys(detail.overrides).length ? ' · 有手動修改' : ''}
                      </p>
                      <p className="mawb-profile">
                        模板：<strong>{templateLabelFor(detail.templateId)}</strong>
                        {' · '}
                        <select
                          value={lot.mawbProfiles?.[openDigits] ?? ''}
                          disabled={busy}
                          onChange={(event) => void changeMawbProfile(event.target.value)}
                          title="只影響這一張 MAWB"
                        >
                          <option value="">（跟隨 LOT 模板）</option>
                          {templatesForPrefix(openDigits.slice(0, 3)).map((template) => (
                            <option key={template.id} value={template.id}>
                              {templateTitle(
                                template,
                                settings?.airlines[template.prefix] ?? null,
                                settings?.issuingCarriers[template.issuingCarrier] ?? null,
                              )}
                            </option>
                          ))}
                        </select>
                        <small className="muted"> 只影響這一張</small>
                      </p>
                    </div>
                    <div className="actions">
                      <button type="button" onClick={() => void save()} disabled={busy}>
                        儲存草稿
                      </button>
                      <button type="button" onClick={() => void resetOverrides()} disabled={busy}>
                        還原規則
                      </button>
                      <button type="button" onClick={() => void preview()} disabled={busy}>
                        預覽
                      </button>
                      <button type="button" onClick={() => void generate([openDigits])} disabled={busy}>
                        產生 PDF
                      </button>
                    </div>
                  </div>

                  {draftWarnings.length > 0 && (
                    <ul className="warnings">
                      {draftWarnings.map((warning) => (
                        <li key={warning}>{warning}</li>
                      ))}
                    </ul>
                  )}

                  <div className="editor-body">
                    <div className="fields">
                      {GROUPS.map((group) => (
                        <section key={group.title}>
                          <h3>{group.title}</h3>
                          {group.keys.map((key) => {
                            const value = draft[key] ?? '';
                            const multiline = value.includes('\n');
                            return (
                              <label key={key} className="field">
                                <span>{FIELD_LABELS[key]}</span>
                                <textarea
                                  rows={multiline ? 4 : 1}
                                  value={value}
                                  onChange={(event) =>
                                    setDraft((current) => ({ ...current, [key]: event.target.value }))
                                  }
                                />
                              </label>
                            );
                          })}
                        </section>
                      ))}
                    </div>

                    <div className="preview">
                      {previewUrl ? (
                        <iframe title="MAWB preview" src={previewUrl} />
                      ) : (
                        <p className="muted">按「預覽」查看目前編輯內容（未儲存也可以預覽）。</p>
                      )}
                    </div>
                  </div>

                  {detail.revisions.length > 0 && (
                    <div className="versions">
                      <h3>歷史版本</h3>
                      <table className="grid">
                        <thead>
                          <tr>
                            <th>版本</th>
                            <th>底圖</th>
                            <th>產生時間</th>
                            <th>狀態</th>
                            <th>PDF</th>
                            <th>操作</th>
                          </tr>
                        </thead>
                        <tbody>
                          {[...detail.revisions].reverse().map((revision) => (
                            <tr key={revision.rev}>
                              <td>{revisionLabel(revision.rev)}</td>
                              <td>{revision.base}</td>
                              <td className="cell-note">{formatTimestamp(revision.createdAt)}</td>
                              <td>
                                {revision.voidedAt ? (
                                  <span className="status voided">作廢</span>
                                ) : (
                                  <span className="status created">有效</span>
                                )}
                              </td>
                              <td>
                                <a
                                  href={api.pdfUrl(lot.id, openDigits, revision.rev)}
                                  target="_blank"
                                  rel="noreferrer"
                                >
                                  開啟
                                </a>
                                {' · '}
                                <a
                                  href={api.downloadUrl(lot.id, openDigits, revision.rev)}
                                  download={revision.file}
                                >
                                  下載
                                </a>
                              </td>
                              <td>
                                <button
                                  type="button"
                                  className="link"
                                  disabled={busy}
                                  onClick={() =>
                                    void toggleVoid(revision.rev, !revision.voidedAt)
                                  }
                                >
                                  {revision.voidedAt ? '恢復' : '作廢'}
                                </button>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              )}
            </>
          )}
        </main>
      </div>

      {mappingOpen && inspection && (
        <div
          className="modal-backdrop"
          role="presentation"
          onClick={() => setMappingOpen(false)}
        >
          <div
            className="modal mapping-modal"
            role="dialog"
            aria-modal="true"
            aria-label="預覽與定義欄位"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="modal-head">
              <div>
                <h2>預覽與定義欄位</h2>
                <p className="muted small">
                  {inspection.fileName} — {inspection.sheetName} · 資料起始列{' '}
                  <input
                    className="row-input"
                    type="number"
                    min={1}
                    value={dataStartInput}
                    onChange={(event) => setDataStartInput(event.target.value)}
                  />
                  <button type="button" disabled={busy} onClick={() => void applyDataStart()}>
                    套用
                  </button>
                </p>
                <p className="muted small">
                  將上方「未指派」標籤拖到欄位，或雙擊未指派標籤讓系統依標題自動找欄位；
                  拖曳已指派標籤可搬到其他欄位，雙擊已指派標籤可取消指派。
                  表頭右緣可拖曳調整欄寬，雙擊分隔線恢復預設寬度。
                </p>
                {inspectionRebuilt && (
                  <p className="muted small">
                    此 LOT 沒有保留原始航班表，以下是用已儲存的資料列重建的標準欄位（A–O）。
                    「套用欄位定義」會用這份重建內容重新讀取資料列，已產生的版本與手動修改都會保留；
                    重新匯入原始航班表即可改用原始欄位。
                  </p>
                )}
                {inspectionFrom === 'lot' && !inspectionRebuilt && (
                  <p className="muted small">
                    這是已建立的 LOT：按「套用欄位定義」會用保留的航班表重新讀取資料列，
                    已產生的版本與手動修改都會保留。
                  </p>
                )}
              </div>
              <div className="actions">
                <button type="button" onClick={() => setColumnWidths({})}>
                  重設欄寬
                </button>
                <button type="button" onClick={() => setMappingOpen(false)}>
                  關閉
                </button>
              </div>
            </div>

            <div className="modal-body mapping-body">
              <div
                className="unassigned"
                onDragOver={(event) => event.preventDefault()}
                onDrop={dropOnUnassigned}
              >
                <strong>未指派：</strong>
                {unassignedFields.length === 0 ? (
                  <span className="muted">（全部已指派）</span>
                ) : (
                  unassignedFields.map((field) => (
                    <span
                      key={field}
                      className="tag"
                      draggable
                      onDragStart={startTagDrag(field)}
                      onDoubleClick={() => autoAssignField(field)}
                      title={`${FLIGHT_FIELD_LABELS[field]}：雙擊自動尋找欄位`}
                    >
                      {FLIGHT_FIELD_TAGS[field]}
                    </span>
                  ))
                )}
              </div>
              {mappingNote && <p className="mapping-note">{mappingNote}</p>}

              <div className="preview-wrap">
                <table className="preview-table" style={{ width: `${previewWidth}px` }}>
                  <colgroup>
                    <col style={{ width: `${ROW_NUMBER_WIDTH}px` }} />
                    {inspection.columns.map((column) => (
                      <col
                        key={column.index}
                        style={{ width: `${widthFor(columnWidths, column.letter)}px` }}
                      />
                    ))}
                  </colgroup>
                  <thead>
                    <tr>
                      <th className="row-number">列</th>
                      {inspection.columns.map((column) => {
                        const field = fieldForColumn(column.index);
                        return (
                          <th
                            key={column.index}
                            className="drop-column"
                            onDragOver={(event) => {
                              event.preventDefault();
                              event.dataTransfer.dropEffect = 'move';
                            }}
                            onDrop={dropOnColumn(column.index)}
                          >
                            <span className="column-letter">{column.letter}</span>
                            {field ? (
                              <span
                                className="tag assigned"
                                draggable
                                onDragStart={startTagDrag(field)}
                                onDoubleClick={() => unassignField(field)}
                                title="雙擊取消指派"
                              >
                                {FLIGHT_FIELD_TAGS[field]}
                              </span>
                            ) : (
                              <span className="tag empty">未指派</span>
                            )}
                            <span className="column-header" title={column.text}>
                              {column.text || '（空白）'}
                            </span>
                            <ColumnResizer
                              width={widthFor(columnWidths, column.letter)}
                              onResize={(width) => resizeColumn(column.letter, width)}
                            />
                          </th>
                        );
                      })}
                    </tr>
                  </thead>
                  <tbody>
                    {inspection.preview.map((row) => (
                      <tr key={row.rowNumber}>
                        <td className="row-number">{row.rowNumber}</td>
                        {row.cells.map((cell, index) => (
                          <td key={index} title={cell}>
                            {cell}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            <div className="modal-foot">
              <button
                type="button"
                disabled={busy || mapping.mawb === undefined}
                onClick={() => void applyInspection()}
              >
                套用欄位定義
              </button>
              <button type="button" disabled={busy} onClick={() => setMappingOpen(false)}>
                取消
              </button>
            </div>
          </div>
        </div>
      )}

      {changelogOpen && (
        <div
          className="modal-backdrop"
          role="presentation"
          onClick={() => setChangelogOpen(false)}
        >
          <div
            className="modal"
            role="dialog"
            aria-modal="true"
            aria-label="更新紀錄"
            onClick={(event) => event.stopPropagation()}
          >
            <div className="modal-head">
              <div>
                <h2>更新紀錄</h2>
                <p className="muted small">最近更新：{changelog[0]?.title ?? '—'}</p>
              </div>
              <button type="button" onClick={() => setChangelogOpen(false)}>
                關閉
              </button>
            </div>
            <div className="modal-body">
              {changelog.length === 0 ? (
                <p className="muted">尚未有更新紀錄（CHANGELOG.md 不存在或為空）。</p>
              ) : (
                changelog.map((entry) => (
                  <section key={entry.title}>
                    <h3>{entry.title}</h3>
                    <ul>
                      {entry.items.map((item, index) => (
                        <li key={`${entry.title}-${index}`}>{item}</li>
                      ))}
                    </ul>
                  </section>
                ))
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

