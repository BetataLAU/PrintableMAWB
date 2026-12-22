/**
 * The single TACT rates list: imported cities (waiting for a 3-letter code) and
 * the real destinations (code assigned, rates + lock + delete).
 */

import { useMemo, useRef, useState } from 'react';
import {
  addDestination,
  deleteDestination,
  mergePending,
  promotePending,
  renameDestination,
} from '../../shared/settings/destinations';
import { hasTactRate, TACT_FIELDS, type TactFieldKey } from '../../shared/settings/tact';
import type { Settings, TactRates } from '../../shared/settings/types';
import { api } from '../api';
import { CodeInput, Section } from './fields';
import { patchRecord } from './helpers';

interface TactRatesSectionProps {
  settings: Settings;
  onChange: (settings: Settings) => void;
  onNotify: (message: string) => void;
  /** Saving locks every row; locking a row triggers it right away. */
  onSave: () => void;
  saving: boolean;
}

/** One table row: a destination, or an imported city without a code yet. */
interface RateRow {
  key: string;
  /** Empty while the city is still waiting for its 3-letter code. */
  code: string;
  name: string;
  country: string;
  rates: TactRates;
  pendingId: string | null;
}

interface RowActions {
  onCode: (code: string) => boolean;
  onName: (name: string) => void;
  onCountry: (country: string) => boolean;
  onTier: (key: TactFieldKey, value: number) => void;
  onLock: () => void;
  onRemove: () => void;
}

const CODE = /^[A-Z]{3}$/u;
const COUNTRY = /^[A-Z]{2}$/u;
/** Waiting rows rendered without a search (700+ imports would be too many for the DOM). */
const LIMIT_WAITING = 60;
const LIMIT_SEARCH = 120;
const TIER_COLUMNS = TACT_FIELDS.length;
const COLUMNS = TIER_COLUMNS + 5;

/** One row: editable while unlocked, read-only when locked (destinations only). */
function RateRowView({
  row,
  locked,
  saving,
  actions,
}: {
  row: RateRow;
  locked: boolean;
  /** True while a save is in flight: the lock button cannot fire again. */
  saving: boolean;
  actions: RowActions;
}): JSX.Element {
  const waiting = row.pendingId !== null;
  return (
    <tr>
      <td className="mono">
        {waiting || !locked ? (
          <CodeInput
            value={row.code}
            placeholder="代碼"
            ariaLabel={`${row.name} 三字碼`}
            onCommit={actions.onCode}
          />
        ) : (
          row.code
        )}
      </td>
      <td>
        {waiting || locked ? (
          row.name
        ) : (
          <input
            className="settings-name-input"
            aria-label={`${row.code} 全名`}
            value={row.name}
            onChange={(event) => actions.onName(event.target.value)}
          />
        )}
      </td>
      <td className="mono">
        {waiting || !locked ? (
          <CodeInput
            value={row.country}
            maxLength={2}
            placeholder="GB"
            ariaLabel={`${row.code || row.name} 國別`}
            onCommit={actions.onCountry}
          />
        ) : (
          row.country || '—'
        )}
      </td>
      {TACT_FIELDS.map((field) => (
        <td key={field.key}>
          <input
            className="settings-tier-input"
            type="number"
            step="0.01"
            min="0"
            placeholder="—"
            aria-label={`${row.code || row.name} ${field.label}`}
            disabled={!waiting && locked}
            value={row.rates[field.key] ?? ''}
            onChange={(event) => actions.onTier(field.key, Number(event.target.value))}
          />
        </td>
      ))}
      <td>
        {waiting ? (
          <span className="muted small">待加入</span>
        ) : (
          <button
            type="button"
            className={locked ? 'settings-lock locked' : 'settings-lock open'}
            aria-pressed={locked}
            disabled={saving}
            title={
              locked
                ? `${row.code} 已鎖定，按一下改為可修改`
                : `${row.code} 可修改，按一下會鎖定並立即儲存`
            }
            onClick={actions.onLock}
          >
            {locked ? '已鎖' : '可修改'}
          </button>
        )}
      </td>
      <td>
        <button type="button" className="link" onClick={actions.onRemove}>
          刪除
        </button>
      </td>
    </tr>
  );
}

/** Grey separator that introduces a group of rows. */
function GroupRow({ label }: { label: string }): JSX.Element {
  return (
    <tr>
      <td colSpan={COLUMNS} className="muted small">
        {label}
      </td>
    </tr>
  );
}

export function TactRatesSection({
  settings,
  onChange,
  onNotify,
  onSave,
  saving,
}: TactRatesSectionProps): JSX.Element {
  const [query, setQuery] = useState('');
  const [newCode, setNewCode] = useState('');
  const [newName, setNewName] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);

  const pending = settings.rates.pending ?? [];
  const destinationCount = Object.keys(settings.destinations).length;

  const rows = useMemo<RateRow[]>(() => {
    const list: RateRow[] = [
      ...Object.entries(settings.destinations).map(([code, destination]) => ({
        key: `d_${code}`,
        code,
        name: destination.name,
        country: destination.country ?? '',
        rates: settings.rates.iata[code] ?? {},
        pendingId: null,
      })),
      ...pending.map((row) => ({
        key: `p_${row.id}`,
        code: '',
        name: row.name,
        country: row.country,
        rates: row.rates,
        pendingId: row.id,
      })),
    ];
    return list.sort((a, b) => a.name.localeCompare(b.name) || a.code.localeCompare(b.code));
  }, [settings.destinations, settings.rates.iata, pending]);

  const searching = query.trim() !== '';
  const matched = useMemo(() => {
    if (!searching) return rows;
    const text = query.trim().toLowerCase();
    return rows.filter((row) =>
      `${row.code} ${row.name} ${row.country}`.toLowerCase().includes(text),
    );
  }, [rows, query, searching]);

  /** Destinations are always listed; the long "waiting" list is capped unless searching. */
  const assigned = matched.filter((row) => row.pendingId === null);
  const waiting = matched.filter((row) => row.pendingId !== null);
  const shownAssigned = searching ? assigned.slice(0, LIMIT_SEARCH) : assigned;
  const shownWaiting = waiting.slice(0, searching ? LIMIT_SEARCH : LIMIT_WAITING);

  /** Destinations start locked; only the unlocked ones can be edited. */
  const isLocked = (code: string): boolean => settings.rates.editable[code] !== true;

  const setDestinationTier = (code: string, key: TactFieldKey, value: number): void => {
    const iata = { ...settings.rates.iata };
    const rates = { ...(iata[code] ?? {}) };
    if (value > 0) rates[key] = value;
    else delete rates[key];
    if (hasTactRate(rates)) iata[code] = rates;
    else delete iata[code];
    onChange({ ...settings, rates: { ...settings.rates, iata } });
  };

  /** Imported cities keep their rates in the pending list until a code is typed. */
  const setPendingTier = (id: string, key: TactFieldKey, value: number): void => {
    const next = pending.map((row) => {
      if (row.id !== id) return row;
      const rates = { ...row.rates };
      if (value > 0) rates[key] = value;
      else delete rates[key];
      return { ...row, rates };
    });
    onChange({ ...settings, rates: { ...settings.rates, pending: next } });
  };

  /**
   * Destination locks. Locking (可修改 → 已鎖) is the same as saving: the row is
   * persisted right away and saving locks every row again. Unlocking stays local.
   */
  const toggleLock = (code: string): void => {
    const locking = settings.rates.editable[code] === true;
    const editable = { ...settings.rates.editable };
    if (locking) delete editable[code];
    else editable[code] = true;
    onChange({ ...settings, rates: { ...settings.rates, editable } });
    if (locking) onSave();
  };

  const rename = (from: string, to: string): boolean => {
    if (!CODE.test(to)) {
      onNotify('三字碼必須是 3 個大寫英文字母。');
      return false;
    }
    if (settings.destinations[to]) {
      onNotify(`${to} 已經存在。`);
      return false;
    }
    onChange(renameDestination(settings, from, to));
    onNotify(`已把 ${from} 改為 ${to}（費率與模板覆寫一併搬移），記得按右上角儲存。`);
    return true;
  };

  /** Filling the code of an imported city turns it into a real destination. */
  const assign = (id: string, code: string): boolean => {
    const result = promotePending(settings, id, code);
    if (result.error) {
      onNotify(result.error);
      return false;
    }
    onChange(result.settings);
    onNotify(`已加入 ${code}（費率一併寫入，要改請先按「可修改」）。`);
    return true;
  };

  const setName = (code: string, name: string): void => {
    onChange({ ...settings, destinations: patchRecord(settings.destinations, code, { name }) });
  };

  /** Country code of a destination: 2 upper-case letters or empty. */
  const setCountry = (code: string, country: string): boolean => {
    if (country !== '' && !COUNTRY.test(country)) {
      onNotify('國別必須是 2 個大寫英文字母（或留空）。');
      return false;
    }
    onChange({ ...settings, destinations: patchRecord(settings.destinations, code, { country }) });
    return true;
  };

  /** Country code of an imported city (kept until it gets a destination code). */
  const setPendingCountry = (id: string, country: string): boolean => {
    if (country !== '' && !COUNTRY.test(country)) {
      onNotify('國別必須是 2 個大寫英文字母（或留空）。');
      return false;
    }
    const next = pending.map((row) => (row.id === id ? { ...row, country } : row));
    onChange({ ...settings, rates: { ...settings.rates, pending: next } });
    return true;
  };


  const addPort = (): void => {
    const code = newCode.trim().toUpperCase();
    const name = newName.trim();
    if (!CODE.test(code)) {
      onNotify('三字碼必須是 3 個大寫英文字母。');
      return;
    }
    if (settings.destinations[code]) {
      onNotify(`${code} 已經存在。`);
      return;
    }
    if (!name) {
      onNotify('請輸入 FULL NAME（目的站全名）。');
      return;
    }
    onChange(addDestination(settings, code, name.toUpperCase()));
    setNewCode('');
    setNewName('');
    onNotify(`已新增 ${code}（可修改），填好費率後可再鎖定。`);
  };

  const removeDestination = (code: string): void => {
    if (!window.confirm(`確定刪除目的站 ${code}（連同 IATA 費率）？`)) return;
    const result = deleteDestination(settings, code);
    if (result.blockedBy.length > 0) {
      onNotify(`仍有模板覆寫 ${code}：${result.blockedBy.join('、')}，請先在「模板」移除覆寫。`);
      return;
    }
    onChange(result.settings);
    onNotify(`已刪除目的站 ${code}。`);
  };

  const removePending = (id: string): void => {
    onChange({
      ...settings,
      rates: { ...settings.rates, pending: pending.filter((row) => row.id !== id) },
    });
  };

  const clearPending = (): void => {
    if (!window.confirm(`確定清除 ${pending.length} 筆未加入的匯入城市？`)) return;
    onChange({ ...settings, rates: { ...settings.rates, pending: [] } });
  };

  const upload = async (files: FileList | null): Promise<void> => {
    const chosen = files ? Array.from(files) : [];
    if (chosen.length === 0) return;
    setBusy(true);
    setError(null);
    try {
      const cities = await api.importTact(chosen);
      const merged = mergePending(settings, cities);
      onChange(merged.settings);
      onNotify(
        `已匯入 ${merged.added} 個城市` +
          (merged.skipped > 0 ? `（略過 ${merged.skipped} 筆重複）` : '') +
          '。填好三字碼即加入目的站，最後按右上角儲存。',
      );
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
      if (fileRef.current) fileRef.current.value = '';
    }
  };


  return (
    <Section
      title="TACT 費率 / 目的站"
      hint="上傳 TACT rate book PDF（HKG 出口）匯入城市（三字碼留空），填上三字碼按 Enter 即成為正式目的站。目的站預設「已鎖」，按一下變「可修改」才可改代碼、FULL NAME 與 6 個費率；把某列按回「已鎖」會立即儲存（等同右上角「儲存」）並把全部列上鎖。MIN 是最低收費（金額），N / 45+ / 100+ / 300+ / 500+ 是 HKD/kg（100+ / 300+ / 500+ 可留空）。模板的費率覆寫請到「模板」分頁設定。"
    >
      <div className="settings-wide actions">
        <input
          ref={fileRef}
          type="file"
          accept="application/pdf"
          multiple
          disabled={busy}
          aria-label="選擇 TACT rate book PDF"
          onChange={(event) => void upload(event.target.files)}
        />
        <span className="muted small">
          {busy ? '解析中…' : `目的站 ${destinationCount}｜待補 ${pending.length}`}
        </span>
        {pending.length > 0 && (
          <button type="button" onClick={clearPending}>
            清除全部待補
          </button>
        )}
      </div>
      {error && <p className="settings-wide settings-error">{error}</p>}
      <div className="settings-wide settings-search-row">
        <input
          type="search"
          className="search-input"
          placeholder="搜尋三字碼 / 城市（例：STN / LONDON）"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
          aria-label="搜尋 TACT 費率的目的站"
        />
        <span className="muted small">
          顯示 {shownAssigned.length + shownWaiting.length} / {rows.length} 筆
        </span>
      </div>
      <div className="settings-wide settings-create">
        <input
          className="settings-dest-input"
          maxLength={3}
          placeholder="STN"
          aria-label="新目的站三字碼"
          value={newCode}
          onChange={(event) => setNewCode(event.target.value.toUpperCase())}
        />
        <input
          placeholder="FULL NAME（例：STANSTED）"
          aria-label="新目的站全名"
          value={newName}
          onChange={(event) => setNewName(event.target.value)}
        />
        <button type="button" onClick={addPort}>
          新增目的站
        </button>
      </div>
      <div className="settings-wide settings-table-scroll">
        <table className="grid compact">
          <thead>
            <tr>
              <th>三字碼</th>
              <th>城市 / FULL NAME</th>
              <th>國別</th>
              {TACT_FIELDS.map((field) => (
                <th key={field.key} title={field.unit}>
                  {field.label}
                </th>
              ))}
              <th title="鎖住後這一列的代碼、名稱與 6 個費率都不可修改">費率鎖定</th>
              <th />
            </tr>
          </thead>
          <tbody>

            {!searching && shownAssigned.length > 0 && (
              <GroupRow label={`已加入目的站（${shownAssigned.length}）`} />
            )}
            {shownAssigned.map((row) => (
              <RateRowView
                key={row.key}
                row={row}
                locked={isLocked(row.code)}
                saving={saving}
                actions={{
                  onCode: (next) => rename(row.code, next),
                  onName: (name) => setName(row.code, name),
                  onCountry: (country) => setCountry(row.code, country),
                  onTier: (key, value) => setDestinationTier(row.code, key, value),
                  onLock: () => toggleLock(row.code),
                  onRemove: () => removeDestination(row.code),
                }}
              />
            ))}
            {!searching && shownWaiting.length > 0 && (
              <GroupRow
                label={`待補三字碼（顯示 ${shownWaiting.length} / ${waiting.length} 筆，請用上面的搜尋找城市）`}
              />
            )}
            {shownWaiting.map((row) => (
              <RateRowView
                key={row.key}
                row={row}
                locked={false}
                saving={saving}
                actions={{
                  onCode: (code) => assign(row.pendingId!, code),
                  onName: () => undefined,
                  onCountry: (country) => setPendingCountry(row.pendingId!, country),
                  onTier: (key, value) => setPendingTier(row.pendingId!, key, value),
                  onLock: () => undefined,
                  onRemove: () => removePending(row.pendingId!),
                }}
              />
            ))}
            {rows.length === 0 && (
              <tr>
                <td colSpan={COLUMNS} className="muted">
                  尚無目的站或匯入資料：可用上面的 PDF 匯入，或按「新增目的站」。
                </td>
              </tr>
            )}
            {rows.length > 0 && matched.length === 0 && (
              <tr>
                <td colSpan={COLUMNS} className="muted">
                  沒有符合「{query.trim()}」的三字碼或城市。
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </Section>
  );
}

