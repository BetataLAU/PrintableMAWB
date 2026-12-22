/** Shared "other charges" profiles: six rows (left column 1-3, right 4-6). */

import { useEffect, useState } from 'react';
import { formatDecimal } from '../../shared/decimal';
import { todayIso } from '../../shared/dates';
import type { ChargeLineRule } from '../../shared/rules/charges';
import { airlineLabel, fuelRowFor } from '../../shared/settings/fuelSeries';
import type { ChargeProfileSettings, Settings } from '../../shared/settings/types';
import { templatesUsingProfile } from '../../shared/settings/usage';
import { ChargeLineEditor, SECURITY_STATEMENT } from './ChargeLineEditor';
import { Section, TextAreaField, TextField } from './fields';
import { patchRecord, idsSortedByName, insertByName, uniqueId } from './helpers';

interface ChargesTabProps {
  settings: Settings;
  selectedId: string | null;
  onSelect: (id: string) => void;
  onChange: (settings: Settings) => void;
  onNotify: (message: string) => void;
  /** Set when another tab linked into this editor (模板 → 編輯這個費用組合). */
  onBack?: () => void;
  /** Text of the back link, e.g. 回到模板. */
  backLabel?: string;
  /** Saved settings version: bumping it re-sorts the list by name (存檔後才排序). */
  savedVersion?: number;
}

const SLOTS: { kind: 'agent' | 'carrier'; index: number }[] = [
  { kind: 'agent', index: 0 },
  { kind: 'agent', index: 1 },
  { kind: 'agent', index: 2 },
  { kind: 'carrier', index: 0 },
  { kind: 'carrier', index: 1 },
  { kind: 'carrier', index: 2 },
];

/** Terminal charge / fuel / security — the three rows used most often. */
export const COMMON_ROWS: (ChargeLineRule | null)[] = [
  { label: 'TC', formula: { kind: 'grossWeight', rate: 1.48 } },
  { label: 'FUEL', formula: { kind: 'fuel' } },
  {
    label: 'SC',
    formula: { kind: 'security', rate: 0, asStatement: false, statement: SECURITY_STATEMENT },
  },
];

function lineAt(
  profile: ChargeProfileSettings,
  slot: (typeof SLOTS)[number],
): ChargeLineRule | null {
  return profile[slot.kind][slot.index] ?? null;
}

export function ChargesTab({
  settings,
  selectedId,
  onSelect,
  onChange,
  onNotify,
  onBack,
  backLabel,
  savedVersion = 0,
}: ChargesTabProps): JSX.Element {
  const [query, setQuery] = useState('');
  const [error, setError] = useState<string | null>(null);
  /**
   * List order as of the last save, plus newly added profiles inserted in name
   * order. Full name order is applied on save only, so a profile does not jump
   * around while its 「組合名稱」 is being typed.
   */
  const [order, setOrder] = useState<string[] | null>(null);

  // `savedVersion` alone is the trigger on purpose: right after a save the draft
  // equals the saved settings, so sorting here uses the names just written.
  useEffect(() => {
    setOrder(idsSortedByName(settings.chargeProfiles));
  }, [savedVersion]);

  const profiles = idsSortedByName(settings.chargeProfiles, order ?? [])
    .filter((id) =>
      query.trim()
        ? `${id} ${settings.chargeProfiles[id].label}`
            .toLowerCase()
            .includes(query.trim().toLowerCase())
        : true,
    )
    .map((id) => [id, settings.chargeProfiles[id]] as const);

  const profile = selectedId ? (settings.chargeProfiles[selectedId] ?? null) : null;
  /** Templates assigned to this profile; shown at the bottom of the editor. */
  const usage = templatesUsingProfile(settings, selectedId);

  /**
   * Fuel-formula preview: the rate in effect today for every airline that uses
   * this profile (the actual MAWB uses the flight date + destination haul).
   */
  const fuelPreviews = (() => {
    const prefixes = [...new Set(usage.map((template) => template.prefix))].sort();
    if (prefixes.length === 0) return ['尚無模板使用此組合，無法對應燃油價格。'];
    const today = todayIso();
    return prefixes.map((prefix) => {
      const row = fuelRowFor(settings.fuel, prefix, today);
      const label = airlineLabel(prefix, settings.airlines);
      if (!row) return `${label}：尚未設定燃油價格`;
      const dateText =
        row.effectiveFrom > today
          ? `${row.effectiveFrom} 起生效（尚未生效）`
          : `${row.effectiveFrom} 生效`;
      return `${label}：${dateText} · 短 ${formatDecimal(
        row.shortHaul,
      )}／中 ${formatDecimal(row.mediumHaul)}／長 ${formatDecimal(row.longHaul)} HKD/kg`;
    });
  })();

  const update = (patch: Partial<ChargeProfileSettings>): void => {
    if (!selectedId) return;
    onChange({
      ...settings,
      chargeProfiles: patchRecord(settings.chargeProfiles, selectedId, patch),
    });
  };

  const setLine = (slot: (typeof SLOTS)[number], line: ChargeLineRule | null): void => {
    if (!profile) return;
    const list = [...profile[slot.kind]];
    while (list.length < 3) list.push(null);
    list[slot.index] = line;
    update({ [slot.kind]: list } as Partial<ChargeProfileSettings>);
  };

  const applyCommonRows = (): void => {
    update({ agent: COMMON_ROWS.map((line) => (line ? structuredClone(line) : null)) });
    onNotify('已把 Terminal / Fuel / Security 放入第 1–3 行。');
  };

  /** Puts a just-added profile in name order right away, without waiting for 儲存. */
  const placeInList = (profiles: Settings['chargeProfiles'], id: string): void => {
    setOrder((current) => insertByName(current ?? idsSortedByName(profiles), profiles, id));
  };

  const createProfile = (): void => {
    const id = uniqueId('cp_new', settings.chargeProfiles);
    const created: ChargeProfileSettings = {
      label: '新費用組合',
      agent: COMMON_ROWS.map((line) => (line ? structuredClone(line) : null)),
      carrier: [null, null, null],
    };
    const chargeProfiles = { ...settings.chargeProfiles, [id]: created };
    onChange({ ...settings, chargeProfiles });
    placeInList(chargeProfiles, id);
    onSelect(id);
    onNotify('已新增費用組合（已預填 Terminal / Fuel / Security），清單已依名稱排好。');
  };

  const cloneProfile = (): void => {
    if (!profile || !selectedId) return;
    const id = uniqueId(`${selectedId}_copy`, settings.chargeProfiles);
    const copy: ChargeProfileSettings = {
      ...structuredClone(profile),
      label: `${profile.label}（複製）`,
    };
    const chargeProfiles = { ...settings.chargeProfiles, [id]: copy };
    onChange({ ...settings, chargeProfiles });
    placeInList(chargeProfiles, id);
    onSelect(id);
    onNotify('已複製費用組合；模板要切換才會用到新組合。');
  };

  const removeProfile = (): void => {
    if (!selectedId) return;
    if (usage.length > 0) {
      setError('仍有模板使用這個費用組合，請先切換到其他組合。');
      return;
    }
    const next = { ...settings.chargeProfiles };
    delete next[selectedId];
    onChange({ ...settings, chargeProfiles: next });
    onSelect('');
    onNotify('已刪除費用組合。');
  };

  return (
    <div className="settings-split">
      <div className="settings-list">
        <input
          type="search"
          className="search-input"
          placeholder="搜尋費用組合"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
        />
        <div className="actions">
          <button type="button" onClick={createProfile}>
            新增組合
          </button>
        </div>
        <div className="settings-items">
          {profiles.map(([id, item]) => (
            <button
              key={id}
              type="button"
              className={id === selectedId ? 'settings-item active' : 'settings-item'}
              onClick={() => onSelect(id)}
            >
              <strong>{item.label}</strong>
              <span>
                {id} · {templatesUsingProfile(settings, id).length} 個模板
              </span>
            </button>
          ))}
          {profiles.length === 0 && <p className="muted">沒有符合的費用組合。</p>}
        </div>
      </div>

      <div className="settings-editor">
        {onBack && (
          <div className="settings-back">
            <button type="button" className="link" onClick={onBack}>
              ← {backLabel ?? '返回上一頁'}
            </button>
            <small className="muted">改完要按右上角「儲存」才會寫入。</small>
          </div>
        )}
        <datalist id="charge-rate-presets">
          <option value="1.48" />
          <option value="1.68" />
          <option value="1.88" />
        </datalist>

        {!profile && <p className="muted">從左邊選一個費用組合，或按「新增組合」。</p>}
        {profile && (
          <>
            <div className="settings-editor-head">
              <div>
                <h2>{profile.label}</h2>
              </div>
              <div className="actions">
                <button type="button" onClick={cloneProfile}>
                  另存新組合
                </button>
                <button type="button" className="link" onClick={removeProfile}>
                  刪除
                </button>
              </div>
            </div>
            {error && <p className="settings-error">{error}</p>}

            <Section title="基本">
              <TextField
                label="組合名稱"
                value={profile.label}
                onChange={(value) => update({ label: value })}
              />
            </Section>

            <Section
              title="其他費用（6 行）"
              hint="第 1–3 行印在左欄（Agent），第 4–6 行印在右欄（Carrier）；留空則該行不印。"
            >
              <div className="settings-wide actions">
                <button type="button" onClick={applyCommonRows}>
                  套用常用 3 行（Terminal / Fuel / Security）
                </button>
              </div>
              {SLOTS.map((slot, position) => (
                <ChargeLineEditor
                  key={`${slot.kind}-${slot.index}`}
                  title={`第 ${position + 1} 行（${slot.kind === 'agent' ? '左欄' : '右欄'}）`}
                  line={lineAt(profile, slot)}
                  fuelPreviews={fuelPreviews}
                  onChange={(line) => setLine(slot, line)}
                />
              ))}
            </Section>

            <Section title="聲明文字">
              <TextAreaField
                label="P51 費用聲明"
                value={profile.statement ?? ''}
                onChange={(value) => update({ statement: value })}
                hint="戰險金句啟用時不會印這段（避免重疊）"
              />
              <TextAreaField
                label="A40 備註"
                value={profile.remarkText ?? ''}
                onChange={(value) => update({ remarkText: value })}
                hint="只有 933 這類航空公司會用到，可留空"
              />
            </Section>
            <Section
              title="模板使用情況"
              hint="修改這個費用組合的 6 行會即時套用到下列模板（產生 MAWB 時使用）。"
            >
              <div className="settings-wide">
                <p className="muted small">
                  <span className="mono">{selectedId}</span> · {usage.length} 個模板使用中
                </p>
                {usage.length > 0 ? (
                  <ul className="settings-charge-usage">
                    {usage.map((template) => (
                      <li key={template.id}>
                        <strong>{template.shortName || template.label}</strong>
                        {template.shortName && (
                          <span className="muted small">{template.label}</span>
                        )}
                        {!template.enabled && <span className="badge">已停用</span>}
                      </li>
                    ))}
                  </ul>
                ) : (
                  <p className="muted small">目前沒有模板使用這個組合。</p>
                )}
              </div>
            </Section>
          </>
        )}
      </div>
    </div>
  );
}
