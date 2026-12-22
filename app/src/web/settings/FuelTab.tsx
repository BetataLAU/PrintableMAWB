/** Airline fuel surcharge table: airline + effective date + three haul rates. */

import { useEffect, useMemo, useRef, useState } from 'react';
import {
  applyFuelOrder,
  fuelChartGroups,
  matchesFuelQuery,
  orderFuelRows,
} from '../../shared/settings/fuelSeries';
import { isFuelRowLocked, toggleFuelRowLock } from '../../shared/settings/locks';
import type { FuelRateRow, Settings } from '../../shared/settings/types';
import { DecimalInput, Section } from './fields';
import { FuelChart } from './FuelChart';
import { focusCaretAtEnd, uniqueId } from './helpers';

interface FuelTabProps {
  settings: Settings;
  onChange: (settings: Settings) => void;
  onNotify: (message: string) => void;
  onSave: () => void;
  busy: boolean;
}

function todayIso(): string {
  const now = new Date();
  const local = new Date(now.getTime() - now.getTimezoneOffset() * 60_000);
  return local.toISOString().slice(0, 10);
}

export function FuelTab({ settings, onChange, onNotify, onSave, busy }: FuelTabProps): JSX.Element {
  const [query, setQuery] = useState('');
  /**
   * Frozen row-id order: editing a row never moves it. Only a successful save
   * (settings.version bumps) re-runs the airline / date sorting.
   */
  const [order, setOrder] = useState<string[]>(() =>
    orderFuelRows(settings.fuel).map((row) => row.id),
  );

  useEffect(() => {
    setOrder(orderFuelRows(settings.fuel).map((row) => row.id));
    // Intentionally keyed on the saved version only: edits must not re-sort.
  }, [settings.version]);

  /**
   * Airline inputs by row id, so a freshly added row can be focused with the
   * caret at the end (Backspace clears the default prefix right away).
   */
  const airlineRefs = useRef<Record<string, HTMLInputElement | null>>({});
  const [focusRowId, setFocusRowId] = useState<string | null>(null);

  useEffect(() => {
    if (!focusRowId) return;
    const input = airlineRefs.current[focusRowId];
    setFocusRowId(null);
    focusCaretAtEnd(input);
  }, [focusRowId]);

  const ordered = useMemo(() => applyFuelOrder(order, settings.fuel), [order, settings.fuel]);
  /** The query filters the table as the user types, keeping the frozen order. */
  const shown = useMemo(
    () => ordered.filter((row) => matchesFuelQuery(row, settings.airlines, query)),
    [ordered, settings.airlines, query],
  );
  const searching = query.trim() !== '';
  /** One chart per matching airline; only while searching (looking up past prices). */
  const groups = useMemo(
    () => (searching ? fuelChartGroups(settings.fuel, settings.airlines, query) : []),
    [searching, settings.fuel, settings.airlines, query],
  );

  const airlineOptions = Object.values(settings.airlines)
    .sort((a, b) => a.prefix.localeCompare(b.prefix))
    .map((airline) => ({
      value: airline.prefix,
      label: `${airline.prefix}${airline.code ? ` (${airline.code})` : ''} ${airline.name}`.trim(),
    }));

  const updateRow = (id: string, patch: Partial<FuelRateRow>): void => {
    onChange({
      ...settings,
      fuel: settings.fuel.map((row) => (row.id === id ? { ...row, ...patch } : row)),
    });
  };

  const addRow = (): void => {
    const airline = Object.keys(settings.airlines).sort()[0] ?? '';
    const row: FuelRateRow = {
      id: uniqueId('fuel', Object.fromEntries(settings.fuel.map((item) => [item.id, true]))),
      airline,
      effectiveFrom: todayIso(),
      shortHaul: 0,
      mediumHaul: 0,
      longHaul: 0,
      // A new row starts unlocked so the rates can be typed right away.
      editable: true,
    };
    onChange({ ...settings, fuel: [...settings.fuel, row] });
    // New rows stay at the bottom until the next save, even while being edited.
    setOrder((current) => [...current, row.id]);
    // Clear the filter so the new (unsorted) row is visible right away.
    setQuery('');
    // Focus the airline cell with the caret at the end → Backspace re-types the prefix.
    setFocusRowId(row.id);
    onNotify(
      '已新增燃油價格列（可修改，固定在最後一行），游標已放在「航空公司」，可直接按 Backspace 重新輸入。',
    );
  };

  /**
   * 已鎖 rows are read-only. Locking is the same as saving: the row is persisted
   * right away (saving locks every row again). Unlocking stays local.
   */
  const toggleLock = (id: string): void => {
    const row = settings.fuel.find((item) => item.id === id);
    const locking = row !== undefined && !isFuelRowLocked(row);
    onChange(toggleFuelRowLock(settings, id));
    if (locking) onSave();
  };

  const removeRow = (id: string): void => {
    onChange({ ...settings, fuel: settings.fuel.filter((row) => row.id !== id) });
    setOrder((current) => current.filter((item) => item !== id));
    onNotify('已移除燃油價格列（記得儲存）。');
  };

  return (
    <Section
      title="航司燃油價格"
      hint="產生 MAWB 時會依「航空公司 + 航班日期」取最近一次生效的費率；再按目的站的航程別（短／中／長）選欄位。燃油附加費＝C.W. × 費率。每列預設「已鎖」，按「可修改」才能編輯；按「已鎖」會立即儲存（等同 SAVE）。編輯中的列不會即時重新排序，儲存後才依航空公司與生效日期排序。上方搜尋列可即時篩選（prefix／2 碼代號／名稱／日期），搜尋時下方會顯示該航司的短／中／長程價格趨勢圖。"
    >
      <div className="settings-wide actions">
        <button type="button" onClick={addRow}>
          新增價格列
        </button>
        <button type="button" className="primary" disabled={busy} onClick={onSave}>
          儲存燃油價格
        </button>
      </div>

      <div className="settings-wide settings-search-row">
        <input
          type="search"
          className="search-input"
          placeholder="搜尋航空公司（例：157 / QR / QATAR），輸入即時篩選並在下方顯示趨勢"
          aria-label="搜尋航司燃油價格"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
        />
        <span className="muted small">
          顯示 {shown.length} / {ordered.length} 列
          {searching && groups.length > 0 ? ` · ${groups.length} 家航空公司有記錄` : ''}
        </span>
        {searching && (
          <button type="button" className="link" onClick={() => setQuery('')}>
            清除
          </button>
        )}
      </div>

      {searching && groups.length > 0 && (
        <div className="settings-wide">
          <p className="muted small">
            符合「{query.trim()}」的過往燃油價格趨勢（依生效日期由舊到新；滑鼠移到資料點附近可看三個費率，
            以及每個航程較上一筆的升降百分比：▲ 紅＝上升、▼ 綠＝下降），下方是可編輯的價格明細。
          </p>
          <div className="fuel-chart-list">
            {groups.map((group) => (
              <FuelChart key={group.airline} group={group} />
            ))}
          </div>
        </div>
      )}

      <div className="settings-wide">
        <table className="grid compact">
          <thead>
            <tr>
              <th>航空公司</th>
              <th>生效日期</th>
              <th>短程 HKD/kg</th>
              <th>中程 HKD/kg</th>
              <th>長程 HKD/kg</th>
              <th title="鎖住後這一列的航空公司、日期與 3 個費率都不可修改；儲存後全部回到已鎖">鎖定</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {shown.map((row) => {
              const locked = isFuelRowLocked(row);
              return (
                <tr key={row.id}>
                  <td>
                    <input
                      ref={(node) => {
                        if (node) airlineRefs.current[row.id] = node;
                        else delete airlineRefs.current[row.id];
                      }}
                      className="settings-airline-input"
                      list="fuel-airline-options"
                      value={row.airline}
                      disabled={locked}
                      onChange={(event) =>
                        updateRow(row.id, { airline: event.target.value.trim().slice(0, 3) })
                      }
                      placeholder="157"
                    />
                  </td>
                  <td>
                    <input
                      className="settings-date-input"
                      type="date"
                      value={row.effectiveFrom}
                      disabled={locked}
                      onChange={(event) =>
                        updateRow(row.id, { effectiveFrom: event.target.value })
                      }
                    />
                  </td>
                  <td>
                    <DecimalInput
                      className="settings-rate-input"
                      ariaLabel={`${row.airline || '未指定航空公司'} ${row.effectiveFrom} 短程費率`}
                      value={row.shortHaul}
                      disabled={locked}
                      onChange={(value) => updateRow(row.id, { shortHaul: value })}
                    />
                  </td>
                  <td>
                    <DecimalInput
                      className="settings-rate-input"
                      ariaLabel={`${row.airline || '未指定航空公司'} ${row.effectiveFrom} 中程費率`}
                      value={row.mediumHaul}
                      disabled={locked}
                      onChange={(value) => updateRow(row.id, { mediumHaul: value })}
                    />
                  </td>
                  <td>
                    <DecimalInput
                      className="settings-rate-input"
                      ariaLabel={`${row.airline || '未指定航空公司'} ${row.effectiveFrom} 長程費率`}
                      value={row.longHaul}
                      disabled={locked}
                      onChange={(value) => updateRow(row.id, { longHaul: value })}
                    />
                  </td>
                  <td>
                    <button
                      type="button"
                      className={locked ? 'settings-lock locked' : 'settings-lock open'}
                      aria-pressed={locked}
                      disabled={busy}
                      title={
                        locked
                          ? `${row.airline || '未指定航空公司'} 已鎖定，按一下改為可修改`
                          : `${row.airline || '未指定航空公司'} 可修改，按一下會鎖定並立即儲存`
                      }
                      onClick={() => toggleLock(row.id)}
                    >
                      {locked ? '已鎖' : '可修改'}
                    </button>
                  </td>
                  <td>
                    <button type="button" className="link" onClick={() => removeRow(row.id)}>
                      移除
                    </button>
                  </td>
                </tr>
              );
            })}
            {ordered.length === 0 && (
              <tr>
                <td colSpan={7} className="muted">
                  尚未設定燃油價格。沒有設定時，使用「燃油附加費」的費用行會留空並顯示警告。
                </td>
              </tr>
            )}
            {ordered.length > 0 && shown.length === 0 && (
              <tr>
                <td colSpan={7} className="muted">
                  沒有符合「{query.trim()}」的航空公司或生效日期。
                </td>
              </tr>
            )}
          </tbody>
        </table>
        <datalist id="fuel-airline-options">
          {airlineOptions.map((option) => (
            <option key={option.value} value={option.value}>
              {option.label}
            </option>
          ))}
        </datalist>
      </div>

      <div className="settings-wide">
        <p className="settings-hint">
          航空公司請填 3 位 prefix（例：157）。同一航空公司可有多個生效日期，系統會用「航班日期之前最新的一列」。
          「儲存燃油價格」或把某列由「可修改」按成「已鎖」都會立即儲存，並把全部列設回「已鎖」；
          新增或編輯中的列會固定在原位，儲存後才依航空公司與日期重新排序。
        </p>
      </div>
    </Section>
  );
}
