/** Airline master data (prefix ↔ 2-letter code ↔ printed name/address). */

import { useMemo, useState } from 'react';
import type { AirlineSettings, Settings } from '../../shared/settings/types';
import {
  CheckboxField,
  Section,
  SelectField,
  TextAreaField,
  TextField,
  type Option,
} from './fields';
import { patchRecord, removeRecord } from './helpers';

/**
 * `065 (SV)` on the first line and the airline name on the second, so the long
 * printed names never run into the prefix in the narrow left-hand list.
 */
function AirlineHeading({
  prefix,
  code,
  name,
}: {
  prefix: string;
  code: string;
  name: string;
}): JSX.Element {
  return (
    <>
      {prefix}
      {code ? ` (${code})` : ''}
      {name && (
        <>
          <br />
          {name}
        </>
      )}
    </>
  );
}

interface AirlinesTabProps {
  settings: Settings;
  selectedId: string | null;
  onSelect: (id: string) => void;
  onChange: (settings: Settings) => void;
  onNotify: (message: string) => void;
}

export function AirlinesTab({
  settings,
  selectedId,
  onSelect,
  onChange,
  onNotify,
}: AirlinesTabProps): JSX.Element {
  const [query, setQuery] = useState('');
  const [newPrefix, setNewPrefix] = useState('');
  const [newCode, setNewCode] = useState('');
  const [newName, setNewName] = useState('');
  const [error, setError] = useState<string | null>(null);

  const airlines = useMemo(() => {
    const text = query.trim().toLowerCase();
    return Object.values(settings.airlines)
      .filter((airline) =>
        text
          ? [airline.prefix, airline.code, airline.name, airline.address]
              .join(' ')
              .toLowerCase()
              .includes(text)
          : true,
      )
      .sort((a, b) => a.prefix.localeCompare(b.prefix));
  }, [settings.airlines, query]);

  const airline: AirlineSettings | null = selectedId
    ? (settings.airlines[selectedId] ?? null)
    : null;

  const update = (patch: Partial<AirlineSettings>): void => {
    if (!airline) return;
    onChange({ ...settings, airlines: patchRecord(settings.airlines, airline.prefix, patch) });
  };

  const templateOptions: Option[] = Object.values(settings.templates)
    .filter((template) => template.prefix === airline?.prefix)
    .map((template) => ({ value: template.id, label: template.label }));

  const addAirline = (): void => {
    const prefix = newPrefix.trim();
    if (!/^\d{2,3}$/u.test(prefix)) {
      setError('Prefix 必須是 2–3 位數字。');
      return;
    }
    if (settings.airlines[prefix]) {
      setError('這個 prefix 已存在。');
      return;
    }
    if (!newName.trim()) {
      setError('請輸入航空公司名稱。');
      return;
    }
    const created: AirlineSettings = {
      prefix,
      code: newCode.trim().toUpperCase(),
      name: newName.trim(),
      address: '',
      defaultTemplate: '',
      enabled: true,
    };
    onChange({ ...settings, airlines: { ...settings.airlines, [prefix]: created } });
    onSelect(prefix);
    setNewPrefix('');
    setNewCode('');
    setNewName('');
    setError(null);
    onNotify(`已新增航空公司 ${prefix}，記得補上地址與 2 碼代號。`);
  };

  const removeAirline = (): void => {
    if (!airline) return;
    const used = Object.values(settings.templates).some(
      (template) => template.prefix === airline.prefix,
    );
    if (used) {
      setError('這個航空公司仍有模板在使用，請先停用或刪除模板。');
      return;
    }
    onChange({ ...settings, airlines: removeRecord(settings.airlines, airline.prefix) });
    onSelect('');
    onNotify('已刪除航空公司。');
  };

  return (
    <div className="settings-split">
      <div className="settings-list">
        <input
          type="search"
          className="search-input"
          placeholder="搜尋 prefix / 2 碼 / 名稱"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
        />
        <div className="settings-create">
          <input
            className="settings-dest-input"
            placeholder="157"
            maxLength={3}
            value={newPrefix}
            onChange={(event) => setNewPrefix(event.target.value)}
          />
          <input
            className="settings-dest-input"
            placeholder="QR"
            maxLength={2}
            value={newCode}
            onChange={(event) => setNewCode(event.target.value.toUpperCase())}
          />
          <input
            placeholder="航空公司名稱"
            value={newName}
            onChange={(event) => setNewName(event.target.value)}
          />
          <button type="button" onClick={addAirline}>
            新增
          </button>
        </div>
        {error && <p className="settings-error">{error}</p>}
        <div className="settings-items">
          {airlines.map((item) => (
            <button
              key={item.prefix}
              type="button"
              className={item.prefix === selectedId ? 'settings-item active' : 'settings-item'}
              onClick={() => onSelect(item.prefix)}
            >
              <strong>
                <AirlineHeading prefix={item.prefix} code={item.code} name={item.name} />
              </strong>
              <span>
                {item.enabled ? '使用中' : '已停用'} · {item.address ? '有名稱與地址' : '未填地址'}
              </span>
            </button>
          ))}
          {airlines.length === 0 && <p className="muted">沒有符合的航空公司。</p>}
        </div>
      </div>

      <div className="settings-editor">
        {!airline && <p className="muted">從左邊選一個航空公司，或新增一個。</p>}
        {airline && (
          <>
            <div className="settings-editor-head">
              <div>
                <h2>
                  <AirlineHeading
                    prefix={airline.prefix}
                    code={airline.code}
                    name={airline.name}
                  />
                </h2>
                <p className="muted small">prefix 建立後不可修改（MAWB 前 3 碼）。</p>
              </div>
              <div className="actions">
                <button type="button" className="link" onClick={removeAirline}>
                  刪除
                </button>
              </div>
            </div>

            <Section title="航空公司資料">
              <div className="settings-wide settings-pair">
                <TextField
                  label="Prefix"
                  value={airline.prefix}
                  onChange={() => undefined}
                  mono
                  hint="唯讀"
                />
                <TextField
                  label="2 碼代號"
                  value={airline.code}
                  onChange={(value) => update({ code: value.toUpperCase().slice(0, 2) })}
                  mono
                  hint="例如 QR / 5Y / KZ，用於模板命名與搜尋"
                />
              </div>
              <TextField
                label="名稱"
                value={airline.name}
                onChange={(value) => update({ name: value })}
                wide
                hint="印在 MAWB 左上（Issued by）"
              />
              <TextAreaField
                label="地址"
                value={airline.address}
                onChange={(value) => update({ address: value })}
                rows={3}
                wide
                hint="印在名稱下一行；可留空、可分行輸入"
              />
              <div className="settings-wide settings-pair">
                <SelectField
                  label="預設模板"
                  value={airline.defaultTemplate}
                  options={[{ value: '', label: '（未設定）' }, ...templateOptions]}
                  onChange={(value) => update({ defaultTemplate: value })}
                  hint="LOT 沒有指定模板時使用"
                />
                <CheckboxField
                  label="啟用"
                  checked={airline.enabled}
                  onChange={(checked) => update({ enabled: checked })}
                />
              </div>
            </Section>
          </>
        )}
      </div>
    </div>
  );
}
