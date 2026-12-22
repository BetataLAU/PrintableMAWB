/** Issuing carriers (name, city, RA code and the signature block). */

import { useMemo, useState } from 'react';
import type { IssuingCarrierSettings, Settings } from '../../shared/settings/types';
import { Section, SelectField, TextField, type Option } from './fields';
import { patchRecord, reassignTemplates, removeRecord, slugId } from './helpers';

interface CarriersTabProps {
  settings: Settings;
  selectedId: string | null;
  onSelect: (id: string) => void;
  onChange: (settings: Settings) => void;
  onNotify: (message: string) => void;
}

export function CarriersTab({
  settings,
  selectedId,
  onSelect,
  onChange,
  onNotify,
}: CarriersTabProps): JSX.Element {
  const [query, setQuery] = useState('');
  const [newName, setNewName] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [showReassign, setShowReassign] = useState(false);
  const [replacementId, setReplacementId] = useState('');

  const carriers = useMemo(() => {
    const text = query.trim().toLowerCase();
    return Object.entries(settings.issuingCarriers)
      .filter(([, carrier]) =>
        text
          ? [carrier.name, carrier.city, carrier.raCode, carrier.signatureName]
              .join(' ')
              .toLowerCase()
              .includes(text)
          : true,
      )
      .sort(([, a], [, b]) => a.name.localeCompare(b.name));
  }, [settings.issuingCarriers, query]);

  const carrier = selectedId ? (settings.issuingCarriers[selectedId] ?? null) : null;

  const replacementOptions: Option[] = useMemo(
    () =>
      Object.entries(settings.issuingCarriers)
        .filter(([id]) => id !== selectedId)
        .sort(([, a], [, b]) => a.name.localeCompare(b.name))
        .map(([id, item]) => ({
          value: id,
          label: [item.name, item.city].filter(Boolean).join(' / '),
        })),
    [settings.issuingCarriers, selectedId],
  );

  const selectCarrier = (id: string): void => {
    setShowReassign(false);
    setReplacementId('');
    setError(null);
    onSelect(id);
  };

  const update = (patch: Partial<IssuingCarrierSettings>): void => {
    if (!carrier) return;
    onChange({
      ...settings,
      issuingCarriers: patchRecord(settings.issuingCarriers, selectedId!, patch),
    });
  };

  const templatesUsing = Object.values(settings.templates).filter(
    (template) => template.issuingCarrier === selectedId,
  );

  const addCarrier = (): void => {
    const name = newName.trim();
    if (!name) {
      setError('請輸入簽發代理名稱（例如 AIR GLOBAL LIMITED / HKG）。');
      return;
    }
    const id = slugId('ic', name);
    if (settings.issuingCarriers[id]) {
      setError('這個簽發代理已存在。');
      return;
    }
    const created: IssuingCarrierSettings = {
      name,
      city: 'HKG',
      raCode: '',
      signatureName: 'SPX',
    };
    onChange({
      ...settings,
      issuingCarriers: { ...settings.issuingCarriers, [id]: created },
    });
    onSelect(id);
    setNewName('');
    setError(null);
    onNotify(`已新增簽發代理 ${name}，記得補上 RA code。`);
  };

  const removeCarrier = (): void => {
    if (!carrier || !selectedId) return;
    if (templatesUsing.length > 0) {
      setError(
        `仍有 ${templatesUsing.length} 個模板使用這個簽發代理，請先用右邊的「重新指派並刪除」。`,
      );
      setShowReassign(true);
      setReplacementId((current) =>
        current && current !== selectedId && settings.issuingCarriers[current]
          ? current
          : (replacementOptions[0]?.value ?? ''),
      );
      return;
    }
    onChange({
      ...settings,
      issuingCarriers: removeRecord(settings.issuingCarriers, selectedId),
    });
    setShowReassign(false);
    setReplacementId('');
    onSelect('');
    onNotify('已刪除簽發代理。');
  };

  const reassignAndRemove = (): void => {
    if (!carrier || !selectedId) return;
    const replacement = settings.issuingCarriers[replacementId];
    if (!replacement || replacementId === selectedId) {
      setError('請選擇另一個簽發代理，再把這些模板改過去。');
      return;
    }
    const count = templatesUsing.length;
    onChange({
      ...settings,
      templates: reassignTemplates(settings.templates, selectedId, replacementId),
      issuingCarriers: removeRecord(settings.issuingCarriers, selectedId),
    });
    setShowReassign(false);
    setReplacementId('');
    setError(null);
    onSelect('');
    onNotify(
      `已把 ${count} 個模板改用「${[replacement.name, replacement.city].filter(Boolean).join(' / ')}」，並刪除簽發代理。`,
    );
  };

  return (
    <div className="settings-split">
      <div className="settings-list">
        <input
          type="search"
          className="search-input"
          placeholder="搜尋名稱 / RA code"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
        />
        <div className="settings-create">
          <input
            placeholder="AIR GLOBAL LIMITED / HKG"
            value={newName}
            onChange={(event) => setNewName(event.target.value)}
          />
          <button type="button" onClick={addCarrier}>
            新增
          </button>
        </div>
        {error && <p className="settings-error">{error}</p>}
        <div className="settings-items">
          {carriers.map(([id, item]) => (
            <button
              key={id}
              type="button"
              className={id === selectedId ? 'settings-item active' : 'settings-item'}
              onClick={() => selectCarrier(id)}
            >
              <strong>{[item.name, item.city].filter(Boolean).join(' / ')}</strong>
              <span>
                {item.city || 'HKG'} · {item.raCode || '未設 RA code'} ·{' '}
                {Object.values(settings.templates).filter((t) => t.issuingCarrier === id).length}{' '}
                個模板
              </span>
            </button>
          ))}
          {carriers.length === 0 && <p className="muted">沒有符合的簽發代理。</p>}
        </div>
      </div>

      <div className="settings-editor">
        {!carrier && <p className="muted">從左邊選一個簽發代理，或新增一個。</p>}
        {carrier && (
          <>
            <div className="settings-editor-head">
              <div>
                <h2>{[carrier.name, carrier.city].filter(Boolean).join(' / ')}</h2>
                <p className="muted small">{templatesUsing.length} 個模板使用中 · MAWB 會印「公司名 / 城市」</p>
              </div>
              <div className="actions">
                <button type="button" className="link" onClick={removeCarrier}>
                  刪除
                </button>
              </div>
            </div>

            {showReassign && templatesUsing.length > 0 && (
              <Section
                title="重新指派並刪除"
                hint={`以下 ${templatesUsing.length} 個模板仍使用這個簽發代理：${templatesUsing
                  .map((template) => template.label)
                  .join('、')}。`}
              >
                {replacementOptions.length > 0 ? (
                  <>
                    <SelectField
                      label="模板改用"
                      value={replacementId}
                      options={replacementOptions}
                      onChange={setReplacementId}
                      hint="只更換簽發代理，費用、費率與打單規則不變。"
                    />
                    <div className="settings-field">
                      <span>確認</span>
                      <button type="button" className="primary" onClick={reassignAndRemove}>
                        重新指派並刪除
                      </button>
                    </div>
                  </>
                ) : (
                  <p className="muted small">
                    目前沒有其他簽發代理；請先在左邊新增一個，再回來刪除。
                  </p>
                )}
              </Section>
            )}

            <Section title="簽發代理資料" hint="IATA agent code / Account No 在「模板」裡按航空公司設定；簽名公司也在模板設定。">
              <TextField
                label="公司名"
                value={carrier.name}
                onChange={(value) => update({ name: value })}
                hint="例：AIR GLOBAL LIMITED"
              />
              <TextField label="城市" value={carrier.city} onChange={(value) => update({ city: value })} hint="通常 HKG" />
              <TextField
                label="RA code"
                value={carrier.raCode}
                onChange={(value) => update({ raCode: value })}
                mono
                hint="例：RA20371"
              />
              <TextField
                label="簽名人"
                value={carrier.signatureName}
                onChange={(value) => update({ signatureName: value })}
              />
            </Section>
          </>
        )}
      </div>
    </div>
  );
}
