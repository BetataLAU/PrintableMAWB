/** Global defaults printed on every MAWB. */

import type { Settings, SettingsDefaults } from '../../shared/settings/types';
import { Section, TextAreaField, TextField } from './fields';

interface DefaultsTabProps {
  settings: Settings;
  onChange: (settings: Settings) => void;
}

export function DefaultsTab({ settings, onChange }: DefaultsTabProps): JSX.Element {
  const defaults = settings.defaults;
  const update = (patch: Partial<SettingsDefaults>): void =>
    onChange({ ...settings, defaults: { ...defaults, ...patch } });

  return (
    <>
      <Section title="PDF 固定欄位" hint="所有模板未覆寫時使用這些值。">
        <TextField label="起運站" value={defaults.origin} onChange={(value) => update({ origin: value.toUpperCase() })} mono />
        <TextField label="起運城市" value={defaults.originCity} onChange={(value) => update({ originCity: value })} />
        <TextField label="簽發地" value={defaults.executedPlace} onChange={(value) => update({ executedPlace: value })} />
        <TextField label="Rate class" value={defaults.rateClass} onChange={(value) => update({ rateClass: value.toUpperCase() })} mono />
        <TextField label="幣別" value={defaults.currency} onChange={(value) => update({ currency: value.toUpperCase() })} mono />
        <TextField label="N.V.D. 文字" value={defaults.nvd} onChange={(value) => update({ nvd: value })} />
        <TextField label="Declared value 文字" value={defaults.declaredValue} onChange={(value) => update({ declaredValue: value })} />
        <TextField label="Insurance 文字" value={defaults.insurance} onChange={(value) => update({ insurance: value })} />
      </Section>

      <Section title="固定文字">
        <TextAreaField
          label="預付聲明（A40）"
          value={defaults.prepaidStatement}
          onChange={(value) => update({ prepaidStatement: value })}
          rows={6}
          hint="模板可各自覆寫（例如 488 的 *FREIGHT PREPAID*）"
        />
        <TextAreaField
          label="T/S 字串"
          value={defaults.tsStatement}
          onChange={(value) => update({ tsStatement: value })}
          rows={3}
          hint="{dest} 會換成目的站代碼，例如 T/S CARGO FM CHINA TO {dest} VIA HKG BY TRUCK."
        />
      </Section>
    </>
  );
}
