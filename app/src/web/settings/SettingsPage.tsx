/** Settings shell: load/save, tab navigation, derive and import/export. */

import { useCallback, useEffect, useRef, useState } from 'react';
import { lockRowsForSave } from '../../shared/settings/locks';
import { ApiError, api, type DeriveResult, type Settings, type SettingsMeta } from '../api';
import { AirlinesTab } from './AirlinesTab';
import { CarriersTab } from './CarriersTab';
import { ChargesTab } from './ChargesTab';
import { DefaultsTab } from './DefaultsTab';
import { DestinationsTab } from './DestinationsTab';
import { FuelTab } from './FuelTab';
import { RatesTab } from './RatesTab';
import { ResetConfirmPanel } from './ResetConfirmPanel';
import { TemplatesTab } from './TemplatesTab';

type TabId =
  | 'templates'
  | 'airlines'
  | 'carriers'
  | 'destinations'
  | 'rates'
  | 'fuel'
  | 'charges'
  | 'defaults'
  | 'other';

const TABS: { id: TabId; label: string }[] = [
  { id: 'templates', label: '模板' },
  { id: 'airlines', label: '航空公司' },
  { id: 'carriers', label: '簽發代理' },
  { id: 'destinations', label: '目的站 (短|中|長)' },
  { id: 'rates', label: 'TACT 費率' },
  { id: 'fuel', label: '航司燃油價格' },
  { id: 'charges', label: '其他費用' },
  { id: 'defaults', label: '全域設定' },
  { id: 'other', label: '反推 / 備份' },
];

/** Label of a tab, used by the "← 回到模板" link of a deep-linked editor. */
const tabLabel = (id: TabId): string => TABS.find((item) => item.id === id)?.label ?? '';

const EMPTY_SELECTION: Record<TabId, string | null> = {
  templates: null,
  airlines: null,
  carriers: null,
  destinations: null,
  rates: null,
  fuel: null,
  charges: null,
  defaults: null,
  other: null,
};

interface SettingsPageProps {
  onClose: () => void;
  onSaved: (settings: Settings) => void;
}

export function SettingsPage({ onClose, onSaved }: SettingsPageProps): JSX.Element {
  const [data, setData] = useState<{ settings: Settings; meta: SettingsMeta } | null>(null);
  const [draft, setDraft] = useState<Settings | null>(null);
  const [tab, setTab] = useState<TabId>('templates');
  const [selection, setSelection] = useState<Record<TabId, string | null>>(EMPTY_SELECTION);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [errors, setErrors] = useState<string[]>([]);
  const [notice, setNotice] = useState<string | null>(null);
  const [derive, setDerive] = useState<DeriveResult | null>(null);
  const [assignLots, setAssignLots] = useState(true);
  const [resetOpen, setResetOpen] = useState(false);
  /** Tab we came from when another tab deep-links into an editor (模板 → 其他費用). */
  const [returnTab, setReturnTab] = useState<TabId | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);
  /** Guards against a double save (the fuel "已鎖" button saves on click). */
  const savingRef = useRef(false);

  const load = useCallback(async () => {
    setBusy(true);
    setError(null);
    try {
      const loaded = await api.settings();
      setData(loaded);
      setDraft(loaded.settings);
      onSaved(loaded.settings);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  }, [onSaved]);

  useEffect(() => {
    void load();
  }, [load]);

  const dirty = Boolean(draft && data && JSON.stringify(draft) !== JSON.stringify(data.settings));

  /** Warn before a reload / tab close would throw the unsaved draft away. */
  useEffect(() => {
    if (!dirty) return;
    const warn = (event: BeforeUnloadEvent): void => {
      event.preventDefault();
      event.returnValue = '';
    };
    window.addEventListener('beforeunload', warn);
    return () => window.removeEventListener('beforeunload', warn);
  }, [dirty]);

  /** Switching tab by hand forgets where we came from (no stale back link). */
  const goTab = (id: TabId): void => {
    setTab(id);
    setReturnTab(null);
  };

  const select = (id: TabId) => (value: string) => {
    setSelection((current) => ({ ...current, [id]: value || null }));
  };

  const save = async (): Promise<void> => {
    if (!draft || !data || savingRef.current) return;
    savingRef.current = true;
    setBusy(true);
    setError(null);
    setErrors([]);
    setNotice(null);
    try {
      // Saving freezes the rate tables: every fuel row and TACT rate becomes 已鎖.
      const saved = await api.saveSettings(lockRowsForSave(draft), data.meta.version);
      setData(saved);
      setDraft(saved.settings);
      onSaved(saved.settings);
      setNotice(
        `已儲存設定（v${saved.meta.version}）；燃油價格與 TACT 費率已全部鎖定（要修改請按該列的「可修改」）。`,
      );
    } catch (caught) {
      if (caught instanceof ApiError) {
        setErrors(caught.details.errors ?? []);
        setError(
          caught.details.currentVersion
            ? `${caught.message}（目前版本 v${caught.details.currentVersion}）`
            : caught.message,
        );
      } else {
        setError(caught instanceof Error ? caught.message : String(caught));
      }
    } finally {
      savingRef.current = false;
      setBusy(false);
    }
  };

  const reset = async (): Promise<void> => {
    if (!data) return;
    setBusy(true);
    setError(null);
    setNotice(null);
    try {
      const restored = await api.resetSettings(data.meta.version);
      setData(restored);
      setDraft(restored.settings);
      onSaved(restored.settings);
      setNotice('已還原出廠預設。');
      setResetOpen(false);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const runDerive = async (): Promise<void> => {
    setBusy(true);
    setError(null);
    setNotice(null);
    try {
      const result = await api.deriveSettings();
      setDerive(result.result);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const applyDerive = async (): Promise<void> => {
    if (!data) return;
    setBusy(true);
    setError(null);
    try {
      const applied = await api.applyDerive(assignLots, data.meta.version);
      setData({ settings: applied.settings, meta: applied.meta });
      setDraft(applied.settings);
      onSaved(applied.settings);
      setDerive(null);
      const created = applied.created;
      setNotice(
        `反推完成：新增模板 ${created.templates.length}、航空公司 ${created.airlines.length}、簽發代理 ${created.carriers.length}、費用組合 ${created.profiles.length}、目的站 ${created.destinations.length}` +
          (applied.assigned ? `；已回填 ${applied.assigned} 個 LOT` : ''),
      );
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const importFile = async (file: File | null): Promise<void> => {
    if (!file) return;
    setBusy(true);
    setError(null);
    setNotice(null);
    try {
      const parsed = JSON.parse(await file.text()) as unknown;
      const imported = await api.importSettings(parsed);
      setData(imported);
      setDraft(imported.settings);
      onSaved(imported.settings);
      setNotice(`已匯入設定（v${imported.meta.version}）。`);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      if (fileRef.current) fileRef.current.value = '';
      setBusy(false);
    }
  };

  const close = (): void => {
    if (dirty && !window.confirm('有未儲存的修改，確定離開？')) return;
    onClose();
  };

  const notify = (message: string): void => setNotice(message);

  if (!draft || !data) {
    return (
      <div className="settings-page">
        <header className="settings-topbar">
          <h1>設定</h1>
          <div className="actions">
            <button type="button" onClick={close}>
              返回工作區
            </button>
          </div>
        </header>
        <div className="settings-content">
          {error ? <p className="settings-error">{error}</p> : <p className="muted">載入設定中…</p>}
        </div>
      </div>
    );
  }

  const updatedAt = new Date(data.meta.updatedAt);
  const updatedLabel = Number.isNaN(updatedAt.getTime())
    ? data.meta.updatedAt
    : updatedAt.toLocaleString('zh-TW', { hour12: false });

  return (
    <div className="settings-page">
      <header className="settings-topbar">
        <div>
          <h1>設定</h1>
          <p className="muted small">
            v{data.meta.version} · {updatedLabel}
            {data.meta.seeded ? ' · 目前使用出廠預設（尚未儲存）' : ''}
            {dirty ? ' · 有未儲存修改' : ''}
          </p>
        </div>
        <div className="actions">
          <button type="button" onClick={close}>
            返回工作區
          </button>
          <a className="button" href={api.settingsExportUrl}>
            匯出
          </a>
          <button type="button" onClick={() => fileRef.current?.click()}>
            匯入
          </button>
          <input
            ref={fileRef}
            type="file"
            accept="application/json,.json"
            hidden
            onChange={(event) => void importFile(event.target.files?.[0] ?? null)}
          />
          <button type="button" disabled={busy} onClick={() => void reset()}>
            還原出廠
          </button>
          <button
            type="button"
            className="primary"
            disabled={busy || !dirty}
            onClick={() => void save()}
          >
            儲存
          </button>
        </div>
      </header>

      {error && <div className="banner error">{error}</div>}
      {notice && <div className="banner ok">{notice}</div>}
      {errors.length > 0 && (
        <ul className="settings-error-list">
          {errors.map((item) => (
            <li key={item}>{item}</li>
          ))}
        </ul>
      )}

      <div className="settings-layout">
        <nav className="settings-nav">
          {TABS.map((item) => (
            <button
              key={item.id}
              type="button"
              className={item.id === tab ? 'settings-nav-item active' : 'settings-nav-item'}
              onClick={() => goTab(item.id)}
            >
              {item.label}
            </button>
          ))}
        </nav>
        <main className="settings-content">
          {tab === 'templates' && (
            <TemplatesTab
              settings={draft}
              selectedId={selection.templates}
              onSelect={select('templates')}
              onChange={setDraft}
              onEditProfile={(id) => {
                setSelection((current) => ({ ...current, charges: id }));
                setReturnTab('templates');
                setTab('charges');
              }}
              onNotify={notify}
            />
          )}
          {tab === 'airlines' && (
            <AirlinesTab
              settings={draft}
              selectedId={selection.airlines}
              onSelect={select('airlines')}
              onChange={setDraft}
              onNotify={notify}
            />
          )}
          {tab === 'carriers' && (
            <CarriersTab
              settings={draft}
              selectedId={selection.carriers}
              onSelect={select('carriers')}
              onChange={setDraft}
              onNotify={notify}
            />
          )}
          {tab === 'destinations' && (
            <DestinationsTab
              settings={draft}
              selectedId={selection.destinations}
              onSelect={select('destinations')}
              onChange={setDraft}
              onNotify={notify}
            />
          )}
          {tab === 'rates' && (
            <RatesTab
              settings={draft}
              onChange={setDraft}
              onNotify={notify}
              onSave={() => void save()}
              saving={busy}
            />
          )}
          {tab === 'fuel' && (
            <FuelTab
              settings={draft}
              onChange={setDraft}
              onNotify={notify}
              onSave={() => void save()}
              busy={busy}
            />
          )}
          {tab === 'charges' && (
            <ChargesTab
              settings={draft}
              selectedId={selection.charges}
              onSelect={select('charges')}
              onChange={setDraft}
              onNotify={notify}
              savedVersion={data.meta.version}
              onBack={returnTab ? () => goTab(returnTab) : undefined}
              backLabel={returnTab ? `回到${tabLabel(returnTab)}` : undefined}
            />
          )}
          {tab === 'defaults' && <DefaultsTab settings={draft} onChange={setDraft} />}
          {tab === 'other' && (
            <>
              <section className="settings-section">
                <h3>從現有 LOT 反推</h3>
                <p className="muted small">
                  掃描 data/lots 內所有 LOT 用過的航空公司／簽發代理組合，建立缺少的模板、目的站與主檔；
                  已存在的項目不會被覆蓋，可重複執行。
                </p>
                <div className="actions">
                  <button type="button" disabled={busy} onClick={() => void runDerive()}>
                    掃描現有 LOT
                  </button>
                  {derive && (
                    <>
                      <label className="settings-check">
                        <input
                          type="checkbox"
                          checked={assignLots}
                          onChange={(event) => setAssignLots(event.target.checked)}
                        />
                        同時回填舊 LOT 的模板選擇
                      </label>
                      <button type="button" disabled={busy} onClick={() => void applyDerive()}>
                        套用建議
                      </button>
                    </>
                  )}
                </div>

                {derive && (
                  <>
                    <h4>航空公司／模板</h4>
                    <table className="grid compact">
                      <thead>
                        <tr>
                          <th>Prefix</th>
                          <th>航空公司</th>
                          <th>簽發代理</th>
                          <th>狀態</th>
                          <th>LOT</th>
                        </tr>
                      </thead>
                      <tbody>
                        {derive.templates.map((row) => (
                          <tr key={row.prefix}>
                            <td className="mono">{row.prefix}</td>
                            <td>
                              {row.airlineCode ? `${row.airlineCode} ` : ''}
                              {row.airlineName || '—'}
                            </td>
                            <td>{row.issuingCarrierName || '—'}</td>
                            <td>
                              {row.action === 'exists'
                                ? '已存在'
                                : row.action === 'create'
                                  ? '將新增'
                                  : '無法自動建立'}
                            </td>
                            <td className="muted small">{row.lotIds.join(', ')}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>

                    <h4>目的站</h4>
                    <table className="grid compact">
                      <thead>
                        <tr>
                          <th>代碼</th>
                          <th>名稱</th>
                          <th>狀態</th>
                          <th>LOT</th>
                        </tr>
                      </thead>
                      <tbody>
                        {derive.destinations.map((row) => (
                          <tr key={row.code}>
                            <td className="mono">{row.code}</td>
                            <td>{row.name || '—'}</td>
                            <td>
                              {row.action === 'exists'
                                ? '已存在'
                                : row.action === 'create'
                                  ? '將新增'
                                  : '無法自動建立'}
                            </td>
                            <td className="muted small">{row.lotIds.join(', ')}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>

                    {derive.missingAirlineCodes.length > 0 && (
                      <p className="settings-hint">
                        缺少 2 碼代號：{derive.missingAirlineCodes.join(', ')}（可到「航空公司」補上）
                      </p>
                    )}
                  </>
                )}
              </section>

              <section className="settings-section">
                <h3>備份與還原</h3>
                <p className="muted small">
                  匯出會下載 settings.json；匯入會先驗證再儲存。每次儲存前的舊版會保留在
                  data/settings-history（最多 20 份）。
                </p>
                <div className="actions">
                  <a className="button" href={api.settingsExportUrl}>
                    匯出 JSON
                  </a>
                  <button type="button" onClick={() => fileRef.current?.click()}>
                    匯入 JSON
                  </button>
                  <button
                    type="button"
                    disabled={busy}
                    onClick={() => setResetOpen(true)}
                  >
                    還原出廠預設
                  </button>
                </div>
                {resetOpen && (
                  <ResetConfirmPanel
                    busy={busy}
                    onConfirm={() => void reset()}
                    onCancel={() => setResetOpen(false)}
                  />
                )}
              </section>
            </>
          )}
        </main>
      </div>
    </div>
  );
}
