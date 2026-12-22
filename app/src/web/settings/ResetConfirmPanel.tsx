/** Two-step confirmation panel for the destructive "還原出廠預設" action. */

import { useState } from 'react';

/** The confirm button only arms after typing 「還原」 or RESET. */
export function isResetArmed(text: string): boolean {
  const value = text.trim();
  return value === '還原' || value.toUpperCase() === 'RESET';
}

interface ResetConfirmPanelProps {
  busy: boolean;
  onConfirm: () => void;
  onCancel: () => void;
}

export function ResetConfirmPanel({
  busy,
  onConfirm,
  onCancel,
}: ResetConfirmPanelProps): JSX.Element {
  const [text, setText] = useState('');
  const armed = isResetArmed(text);

  return (
    <div className="settings-danger">
      <h4>還原出廠預設（無法復原）</h4>
      <p>
        會覆蓋：模板、航空公司、簽發代理、目的站與 TACT 費率（含待補的匯入城市）、
        費用組合、燃油價格、全域設定；目前未儲存的修改也會直接丟失。
      </p>
      <p>還原前的設定會存放在 data/settings-history（最多 20 份），可手動取回。</p>
      <label className="settings-danger-confirm">
        <span>確認請輸入「還原」或 RESET：</span>
        <input
          type="text"
          value={text}
          onChange={(event) => setText(event.target.value)}
          aria-label="輸入確認文字以還原出廠預設"
          placeholder="還原 / RESET"
        />
      </label>
      <div className="actions">
        <button type="button" className="danger" disabled={!armed || busy} onClick={onConfirm}>
          {busy ? '還原中…' : '確定還原'}
        </button>
        <button type="button" disabled={busy} onClick={onCancel}>
          取消
        </button>
      </div>
    </div>
  );
}
