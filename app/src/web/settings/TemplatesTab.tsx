/** Template list + editor (the main settings screen). */

import { useMemo, useState } from 'react';
import { searchTemplates, templateTitle } from '../../shared/settings/search';
import { hasTactRate, TACT_FIELDS, type TactFieldKey } from '../../shared/settings/tact';
import type { Settings, TemplateSettings } from '../../shared/settings/types';
import {
  CheckboxField,
  NumberField,
  Section,
  SelectField,
  TextAreaField,
  TextField,
  type Option,
} from './fields';
import {
  patchRecord,
  removeTemplate,
  templateDeleteWarning,
  templateLabel,
  uniqueId,
} from './helpers';

interface TemplatesTabProps {
  settings: Settings;
  selectedId: string | null;
  onSelect: (id: string) => void;
  onChange: (settings: Settings) => void;
  onEditProfile: (profileId: string) => void;
  onNotify: (message: string) => void;
}

export const FREIGHT_OPTIONS: Option[] = [
  { value: 'rate', label: 'TACT 費率' },
  { value: 'asArranged', label: 'AS ARRANGED' },
  { value: 'asAgreed', label: 'AS AGREED' },
];

export const OTHER_OPTIONS: Option[] = [
  { value: 'amount', label: '顯示金額' },
  { value: 'asArranged', label: 'AS ARRANGED' },
  { value: 'asAgreed', label: 'AS AGREED' },
];

export const WEIGHT_OPTIONS: Option[] = [
  { value: 'listing', label: 'LISTING 重量（或航班表毛重）' },
  { value: 'declaredIfHigher', label: '申報計費重量較高時用申報值' },
  { value: 'ceilHalfKg', label: '取較高者並進位到 0.5kg' },
];

export const DATE_OPTIONS: Option[] = [
  { value: 'today', label: '產生當天' },
  { value: 'flightDate', label: '航班日期' },
];

export function TemplatesTab({
  settings,
  selectedId,
  onSelect,
  onChange,
  onEditProfile,
  onNotify,
}: TemplatesTabProps): JSX.Element {
  const [query, setQuery] = useState('');
  const [newPrefix, setNewPrefix] = useState(Object.keys(settings.airlines)[0] ?? '');
  const [newCarrier, setNewCarrier] = useState(
    Object.keys(settings.issuingCarriers)[0] ?? '',
  );
  const [destCode, setDestCode] = useState('');
  const [error, setError] = useState<string | null>(null);

  const matches = useMemo(
    () => searchTemplates(settings, query, { includeDisabled: true }),
    [settings, query],
  );
  const template = selectedId ? (settings.templates[selectedId] ?? null) : null;
  const airline = template ? (settings.airlines[template.prefix] ?? null) : null;
  const carrier = template ? (settings.issuingCarriers[template.issuingCarrier] ?? null) : null;

  const airlineOptions: Option[] = Object.values(settings.airlines)
    .sort((a, b) => a.prefix.localeCompare(b.prefix))
    .map((item) => ({
      value: item.prefix,
      label: `${item.prefix}${item.code ? ` (${item.code})` : ''} ${item.name}`.trim(),
    }));
  const carrierOptions: Option[] = Object.entries(settings.issuingCarriers)
    .sort(([, a], [, b]) => a.name.localeCompare(b.name))
    .map(([id, item]) => ({ value: id, label: item.name }));
  const profileOptions: Option[] = Object.entries(settings.chargeProfiles)
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([id, profile]) => ({ value: id, label: `${profile.label} (${id})` }));

  const update = (patch: Partial<TemplateSettings>): void => {
    if (!template) return;
    onChange({ ...settings, templates: patchRecord(settings.templates, template.id, patch) });
  };

  const createTemplate = (): void => {
    const source = settings.airlines[newPrefix];
    const selectedCarrier = settings.issuingCarriers[newCarrier] ? newCarrier : '';
    if (!source || !selectedCarrier) {
      setError('請先建立航空公司與簽發代理。');
      return;
    }
    const id = uniqueId(`tpl_${newPrefix}`, settings.templates);
    const carrierName = settings.issuingCarriers[selectedCarrier]?.name ?? selectedCarrier;
    const created: TemplateSettings = {
      id,
      label: templateLabel(newPrefix, source.code, carrierName),
      shortName: '',
      alias: '',
      prefix: newPrefix,
      issuingCarrier: selectedCarrier,
      iataCode: '',
      accountNo: '',
      raCode: '',
      signatureName: '',
      signatureCompany: '',
      chargeProfile: Object.keys(settings.chargeProfiles)[0] ?? '',
      rateOverrides: {},
      freightMode: 'rate',
      otherChargesMode: 'amount',
      chargeableWeight: 'listing',
      executedDate: 'today',
      tcRate: { normal: 1.48, bulk: 1.68 },
      prepaidStatement: '',
      currency: '',
      base: 'CNEE_ORANGE',
      enabled: true,
      revision: 1,
      updatedAt: new Date().toISOString(),
    };
    onChange({ ...settings, templates: { ...settings.templates, [id]: created } });
    onSelect(id);
    setError(null);
    onNotify(`已新增模板 ${created.label}`);
  };

  const duplicateTemplate = (): void => {
    if (!template) return;
    const id = uniqueId(`${template.id}_copy`, settings.templates);
    const copy: TemplateSettings = {
      ...structuredClone(template),
      id,
      label: `${template.label} (複製)`,
      shortName: template.shortName ? `${template.shortName}2` : '',
      enabled: true,
      revision: 1,
      updatedAt: new Date().toISOString(),
    };
    onChange({ ...settings, templates: { ...settings.templates, [id]: copy } });
    onSelect(id);
    onNotify('已複製模板，記得修改簽發代理與 IATA code。');
  };

  const deleteTemplate = (): void => {
    if (!template) return;
    if (!window.confirm(templateDeleteWarning(settings, template))) return;
    const label = template.label;
    onChange(removeTemplate(settings, template.id));
    onSelect('');
    setError(null);
    onNotify(`已刪除模板「${label}」；記得按右上角「儲存」才會寫入。`);
  };

  /** Writes one break of one override; 0 / empty removes that break. */
  const setOverrideTier = (code: string, key: TactFieldKey, value: number): void => {
    if (!template) return;
    const rates = { ...(template.rateOverrides[code] ?? {}) };
    if (value > 0) rates[key] = value;
    else delete rates[key];
    update({ rateOverrides: { ...template.rateOverrides, [code]: rates } });
  };

  const addOverride = (): void => {
    if (!template) return;
    const code = destCode.trim().toUpperCase();
    if (!/^[A-Z]{3}$/u.test(code)) {
      setError('費率覆寫需要 3 個英文字母的目的站（例：STN）。');
      return;
    }
    // Start from the IATA breaks so the rows show real numbers to edit.
    const iata = settings.rates.iata[code];
    update({
      rateOverrides: {
        ...template.rateOverrides,
        [code]: hasTactRate(iata) ? { ...iata } : {},
      },
    });
    setDestCode('');
    setError(null);
  };

  return (
    <div className="settings-split">
      <div className="settings-list">
        <input
          type="search"
          className="search-input"
          placeholder="搜尋：157 / QR / AIR GLOBAL / IATA code"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
          aria-label="搜尋模板"
        />
        <div className="settings-create">
          <select value={newPrefix} onChange={(event) => setNewPrefix(event.target.value)}>
            {airlineOptions.map((option) => (
              <option key={option.value} value={option.value}>
                {option.label}
              </option>
            ))}
          </select>
          <select value={newCarrier} onChange={(event) => setNewCarrier(event.target.value)}>
            {carrierOptions.map((option) => (
              <option key={option.value} value={option.value}>
                {option.label}
              </option>
            ))}
          </select>
          <button type="button" onClick={createTemplate}>
            新增模板
          </button>
        </div>
        {error && <p className="settings-error">{error}</p>}
        <div className="settings-items">
          {matches.map((match) => (
            <button
              key={match.template.id}
              type="button"
              className={match.template.id === selectedId ? 'settings-item active' : 'settings-item'}
              onClick={() => onSelect(match.template.id)}
            >
              <strong>{templateTitle(match.template, match.airline, match.carrier)}</strong>
              <span>
                {match.template.enabled ? '使用中' : '已停用'} · {match.template.prefix} ·{' '}
                {match.carrier?.name ?? '—'}
              </span>
            </button>
          ))}
          {matches.length === 0 && <p className="muted">沒有符合「{query}」的模板。</p>}
        </div>
      </div>

      <div className="settings-editor">
        {!template && <p className="muted">從左邊選一個模板，或用上方「新增模板」建立。</p>}
        {template && (
          <>
            <div className="settings-editor-head">
              <div>
                <h2>{template.label}</h2>
                <p className="muted small">
                  {template.prefix}
                  {airline?.code ? ` (${airline.code})` : ''} · {airline?.name ?? '航空公司未設定'} ·{' '}
                  {carrier?.name ?? '簽發代理未設定'}
                </p>
              </div>
              <div className="actions">
                <button type="button" onClick={duplicateTemplate}>
                  複製模板
                </button>
                <button type="button" className="link" onClick={deleteTemplate}>
                  刪除
                </button>
              </div>
            </div>

            <Section title="模板資料">
              <TextField
                label="模板名稱"
                value={template.label}
                onChange={(value) => update({ label: value })}
                hint="例如 157(QR) + AIR GLOBAL LIMITED / HKG"
              />
              <TextField
                label="短名"
                value={template.shortName}
                onChange={(value) => update({ shortName: value })}
                hint="清單用，例如 157(QR)·AGL"
              />
              <TextField
                label="別名 / 關鍵字"
                value={template.alias}
                onChange={(value) => update({ alias: value })}
                hint="搜尋用，空格分隔（例：QR AGL 標準）"
              />
              <SelectField
                label="航空公司"
                value={template.prefix}
                options={airlineOptions}
                onChange={(value) => update({ prefix: value })}
              />
              <SelectField
                label="簽發代理"
                value={template.issuingCarrier}
                options={carrierOptions}
                onChange={(value) => update({ issuingCarrier: value })}
              />
              <TextField
                label="預設底圖"
                value={template.base}
                onChange={(value) => update({ base: value })}
                hint="例如 CNEE_ORANGE（可在「底圖」下拉選擇）"
              />
              <CheckboxField
                label="啟用此模板"
                checked={template.enabled}
                onChange={(checked) => update({ enabled: checked })}
              />
            </Section>

            <Section title="打單資料" hint="空白 = 不列印；RA code / 簽名空白 = 繼承簽發代理。">
              <TextField
                label="IATA agent code"
                value={template.iataCode}
                onChange={(value) => update({ iataCode: value })}
                mono
              />
              <TextField
                label="Account No（可空）"
                value={template.accountNo}
                onChange={(value) => update({ accountNo: value })}
                mono
              />
              <TextField
                label="RA code"
                value={template.raCode}
                onChange={(value) => update({ raCode: value })}
                mono
                hint={carrier?.raCode ? `繼承：${carrier.raCode}` : '簽發代理未設定 RA code'}
              />
              <TextField
                label="簽名人"
                value={template.signatureName}
                onChange={(value) => update({ signatureName: value })}
                hint={carrier?.signatureName ? `繼承：${carrier.signatureName}` : undefined}
              />
              <TextField
                label="簽名公司"
                value={template.signatureCompany}
                onChange={(value) => update({ signatureCompany: value })}
                hint="空白 = 不列印；可針對此模板自訂"
              />
            </Section>

            <Section title="費用與 TACT 費率">
              <SelectField
                label="其他費用組合"
                value={template.chargeProfile}
                options={profileOptions}
                onChange={(value) => update({ chargeProfile: value })}
              />
              <div className="settings-field">
                <span>共用組合</span>
                <button
                  type="button"
                  className="link"
                  onClick={() => onEditProfile(template.chargeProfile)}
                >
                  編輯這個費用組合
                </button>
                <small className="muted">修改共用組合會影響所有引用它的模板。</small>
              </div>
              <div className="settings-wide settings-table-scroll">
                <h4>TACT 費率覆寫</h4>
                <p className="muted small">
                  沒有覆寫的目的站會使用 IATA 預設費率；覆寫會整組取代 IATA 的六個等級。
                </p>
                <table className="grid compact">
                  <thead>
                    <tr>
                      <th>目的站</th>
                      {TACT_FIELDS.map((field) => (
                        <th key={field.key} title={field.unit}>
                          {field.label}
                        </th>
                      ))}
                      <th />
                    </tr>
                  </thead>
                  <tbody>
                    {Object.entries(template.rateOverrides)
                      .sort(([a], [b]) => a.localeCompare(b))
                      .map(([code, rates]) => (
                        <tr key={code}>
                          <td className="mono">{code}</td>
                          {TACT_FIELDS.map((field) => (
                            <td key={field.key}>
                              <input
                                className="settings-tier-input"
                                type="number"
                                step="0.01"
                                min="0"
                                placeholder="—"
                                aria-label={`${code} ${field.label}`}
                                value={rates[field.key] ?? ''}
                                onChange={(event) =>
                                  setOverrideTier(code, field.key, Number(event.target.value))
                                }
                              />
                            </td>
                          ))}
                          <td>
                            <button
                              type="button"
                              className="link"
                              onClick={() => {
                                const next = { ...template.rateOverrides };
                                delete next[code];
                                update({ rateOverrides: next });
                              }}
                            >
                              移除
                            </button>
                          </td>
                        </tr>
                      ))}
                    {Object.keys(template.rateOverrides).length === 0 && (
                      <tr>
                        <td colSpan={TACT_FIELDS.length + 2} className="muted">
                          沒有覆寫，全部使用 IATA 費率。
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
                <div className="actions">
                  <input
                    className="settings-dest-input"
                    maxLength={3}
                    placeholder="STN"
                    value={destCode}
                    onChange={(event) => setDestCode(event.target.value.toUpperCase())}
                  />
                  <button type="button" onClick={addOverride}>
                    新增覆寫（帶入 IATA 費率）
                  </button>
                </div>
              </div>
            </Section>

            <Section title="打單規則" hint="改動後要按右上角「儲存」才會生效。">
              <SelectField
                label="運費模式"
                value={template.freightMode}
                options={FREIGHT_OPTIONS}
                onChange={(value) =>
                  update({ freightMode: value as TemplateSettings['freightMode'] })
                }
                hint="AS ARRANGED / AS AGREED 會蓋過 TACT 費率"
              />
              <SelectField
                label="其他費用顯示"
                value={template.otherChargesMode}
                options={OTHER_OPTIONS}
                onChange={(value) =>
                  update({ otherChargesMode: value as TemplateSettings['otherChargesMode'] })
                }
              />
              <SelectField
                label="計費重量"
                value={template.chargeableWeight}
                options={WEIGHT_OPTIONS}
                onChange={(value) =>
                  update({ chargeableWeight: value as TemplateSettings['chargeableWeight'] })
                }
              />
              <SelectField
                label="執行日期"
                value={template.executedDate}
                options={DATE_OPTIONS}
                onChange={(value) =>
                  update({ executedDate: value as TemplateSettings['executedDate'] })
                }
              />
              <NumberField
                label="TC 費率（正常）"
                value={template.tcRate.normal}
                onChange={(value) => update({ tcRate: { ...template.tcRate, normal: value } })}
                step={0.01}
              />
              <NumberField
                label="TC 費率（散艙 B）"
                value={template.tcRate.bulk}
                onChange={(value) => update({ tcRate: { ...template.tcRate, bulk: value } })}
                step={0.01}
              />
              <TextField
                label="幣別"
                value={template.currency}
                onChange={(value) => update({ currency: value.toUpperCase() })}
                hint="空白 = 使用全域預設（HKD）"
              />
            </Section>
          </>
        )}
      </div>
    </div>
  );
}
