/** TACT rates tab: one list for destinations and imported TACT cities. */

import type { Settings } from '../../shared/settings/types';
import { TactRatesSection } from './TactRatesSection';

interface RatesTabProps {
  settings: Settings;
  onChange: (settings: Settings) => void;
  onNotify: (message: string) => void;
  /** Locking a row (可修改 → 已鎖) saves right away, like the fuel table. */
  onSave: () => void;
  saving: boolean;
}

export function RatesTab({
  settings,
  onChange,
  onNotify,
  onSave,
  saving,
}: RatesTabProps): JSX.Element {
  return (
    <TactRatesSection
      settings={settings}
      onChange={onChange}
      onNotify={onNotify}
      onSave={onSave}
      saving={saving}
    />
  );
}
