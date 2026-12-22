/** Destination master data (3-letter code → printed city name). */

import { useMemo, useState } from 'react';
import type { Settings } from '../../shared/settings/types';
import { CodeInput, Field, Section, SelectField, TextField } from './fields';
import { patchRecord, removeRecord } from './helpers';

const HAUL_OPTIONS = [
  { value: 'short', label: '短程（Short Haul）' },
  { value: 'medium', label: '中程（Medium Haul）' },
  { value: 'long', label: '長程（Long Haul）' },
];

interface DestinationsTabProps {
  settings: Settings;
  selectedId: string | null;
  onSelect: (id: string) => void;
  onChange: (settings: Settings) => void;
  onNotify: (message: string) => void;
}

export function DestinationsTab({
  settings,
  selectedId,
  onSelect,
  onChange,
  onNotify,
}: DestinationsTabProps): JSX.Element {
  const [query, setQuery] = useState('');
  const [newCode, setNewCode] = useState('');
  const [newName, setNewName] = useState('');
  const [error, setError] = useState<string | null>(null);

  const destinations = useMemo(() => {
    const text = query.trim().toLowerCase();
    return Object.entries(settings.destinations)
      .filter(([code, item]) =>
        text ? `${code} ${item.name}`.toLowerCase().includes(text) : true,
      )
      .sort(([a], [b]) => a.localeCompare(b));
  }, [settings.destinations, query]);

  const destination = selectedId ? (settings.destinations[selectedId] ?? null) : null;

  const addDestination = (): void => {
    const code = newCode.trim().toUpperCase();
    if (!/^[A-Z]{3}$/u.test(code)) {
      setError('目的站必須是 3 個英文字母（例：STN）。');
      return;
    }
    if (settings.destinations[code]) {
      setError('這個目的站已存在。');
      return;
    }
    if (!newName.trim()) {
      setError('請輸入目的站全名。');
      return;
    }
    onChange({
      ...settings,
      destinations: { ...settings.destinations, [code]: { name: newName.trim(), haul: 'long' } },
    });
    onSelect(code);
    setNewCode('');
    setNewName('');
    setError(null);
    onNotify(`已新增目的站 ${code}，記得在「TACT 費率」設定費率。`);
  };

  const removeDestination = (): void => {
    if (!destination || !selectedId) return;
    const used = Object.values(settings.templates).some(
      (template) => template.rateOverrides[selectedId] !== undefined,
    );
    if (used) {
      setError('有模板為這個目的站設定費率覆寫，請先移除覆寫。');
      return;
    }
    const rates = { ...settings.rates.iata };
    delete rates[selectedId];
    onChange({
      ...settings,
      destinations: removeRecord(settings.destinations, selectedId),
      rates: { ...settings.rates, iata: rates },
    });
    onSelect('');
    onNotify('已刪除目的站與其 IATA 費率。');
  };

  return (
    <div className="settings-split">
      <div className="settings-list">
        <input
          type="search"
          className="search-input"
          placeholder="搜尋代碼 / 城市名稱"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
        />
        <div className="settings-create">
          <input
            className="settings-dest-input"
            placeholder="STN"
            maxLength={3}
            value={newCode}
            onChange={(event) => setNewCode(event.target.value.toUpperCase())}
          />
          <input
            placeholder="STANSTED"
            value={newName}
            onChange={(event) => setNewName(event.target.value)}
          />
          <button type="button" onClick={addDestination}>
            新增
          </button>
        </div>
        {error && <p className="settings-error">{error}</p>}
        <div className="settings-items">
          {destinations.map(([code, item]) => (
            <button
              key={code}
              type="button"
              className={code === selectedId ? 'settings-item active' : 'settings-item'}
              onClick={() => onSelect(code)}
            >
              <strong>{code}</strong>
              <span>
                {item.name} ·{' '}
                {item.haul === 'short' ? '短程' : item.haul === 'medium' ? '中程' : '長程'}
              </span>
            </button>
          ))}
          {destinations.length === 0 && <p className="muted">沒有符合的目的站。</p>}
        </div>
      </div>

      <div className="settings-editor">
        {!destination && <p className="muted">從左邊選一個目的站，或新增一個。</p>}
        {destination && (
          <>
            <div className="settings-editor-head">
              <div>
                <h2>
                  {selectedId} | {destination.name} | {destination.country || '—'}
                </h2>
                <p className="muted small">代碼建立後不可修改（MAWB 目的站欄位）。</p>
              </div>
              <div className="actions">
                <button type="button" className="link" onClick={removeDestination}>
                  刪除
                </button>
              </div>
            </div>

            <Section title="目的站資料">
              <TextField
                label="代碼"
                value={selectedId ?? ''}
                onChange={() => undefined}
                mono
                hint="唯讀"
              />
              <TextField
                label="全名"
                value={destination.name}
                onChange={(value) =>
                  selectedId &&
                  onChange({
                    ...settings,
                    destinations: patchRecord(settings.destinations, selectedId, { name: value }),
                  })
                }
                hint="印在 MAWB 的 Destination 欄"
              />
              <Field label="國別" hint="2 碼國別（例：GB）；可留空">
                <CodeInput
                  value={destination.country ?? ''}
                  maxLength={2}
                  placeholder="GB"
                  ariaLabel={`${selectedId} 國別`}
                  onCommit={(next) => {
                    if (next !== '' && !/^[A-Z]{2}$/u.test(next)) {
                      onNotify('國別必須是 2 個大寫英文字母（或留空）。');
                      return false;
                    }
                    if (selectedId) {
                      onChange({
                        ...settings,
                        destinations: patchRecord(settings.destinations, selectedId, {
                          country: next,
                        }),
                      });
                    }
                    return true;
                  }}
                />
              </Field>
              <SelectField
                label="航程別"
                value={destination.haul}
                options={HAUL_OPTIONS}
                onChange={(value) =>
                  selectedId &&
                  onChange({
                    ...settings,
                    destinations: patchRecord(settings.destinations, selectedId, {
                      haul: value as typeof destination.haul,
                    }),
                  })
                }
                hint="決定燃油附加費使用短／中／長程哪一欄"
              />
            </Section>
          </>
        )}
      </div>
    </div>
  );
}
