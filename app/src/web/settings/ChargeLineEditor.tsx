/** One "other charges" row: code label + formula kind + parameter. */

import type { ChargeFormula, ChargeLineRule } from '../../shared/rules/charges';
import type { Option } from './fields';

export const FORMULA_KINDS: Option[] = [
  { value: 'fixed', label: '固定金額' },
  { value: 'grossWeight', label: 'G.W. × 費率' },
  { value: 'chargeableWeight', label: 'C.W. × 費率' },
  { value: 'fuel', label: '燃油附加費（依航司燃油價格表）' },
  { value: 'security', label: '戰險附加費（C.W. × 費率／金句）' },
  { value: 'tc', label: 'TACT TC（自動）' },
  { value: 'text', label: '純文字' },
  { value: 'manual', label: '手動輸入' },
];

/** Default security wording; {rate} is replaced with the rate. */
export const SECURITY_STATEMENT = 'WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD {rate}';

export function defaultFormula(kind: string): ChargeFormula {
  switch (kind) {
    case 'grossWeight':
      return { kind: 'grossWeight', rate: 0 };
    case 'chargeableWeight':
      return { kind: 'chargeableWeight', rate: 0 };
    case 'fuel':
      return { kind: 'fuel' };
    case 'security':
      return { kind: 'security', rate: 0, asStatement: false, statement: SECURITY_STATEMENT };
    case 'tc':
      return { kind: 'tc' };
    case 'text':
      return { kind: 'text', value: 'AS ARRANGED' };
    case 'manual':
      return { kind: 'manual' };
    default:
      return { kind: 'fixed', value: 0 };
  }
}

export function describeFormula(formula: ChargeFormula): string {
  switch (formula.kind) {
    case 'fixed':
      return `固定 HKD ${formula.value}`;
    case 'grossWeight':
      return `G.W. × ${formula.rate}`;
    case 'chargeableWeight':
      return `C.W. × ${formula.rate}`;
    case 'fuel':
      return 'C.W. × 航司燃油價格（依航班日期與航程別）';
    case 'security':
      return formula.asStatement
        ? `金句：${formula.statement.replace(/\{rate\}/gu, String(formula.rate))}`
        : `C.W. × ${formula.rate}`;
    case 'tc':
      return '計費重量 × TC 費率（正常／散艙）';
    case 'text':
      return `印出「${formula.value}」`;
    case 'manual':
      return '留空，人手填寫';
    default:
      return '';
  }
}

interface ChargeLineEditorProps {
  title: string;
  line: ChargeLineRule | null;
  onChange: (line: ChargeLineRule | null) => void;
  /** Fuel rates + effective dates of the airlines using this profile (fuel formula only). */
  fuelPreviews?: string[];
}

export function ChargeLineEditor({
  title,
  line,
  onChange,
  fuelPreviews,
}: ChargeLineEditorProps): JSX.Element {
  const formula = line?.formula ?? null;
  const setFormula = (next: ChargeFormula): void => {
    if (line) onChange({ ...line, formula: next });
  };

  return (
    <div className="settings-charge-row">
      <label className="settings-check">
        <input
          type="checkbox"
          checked={line !== null}
          onChange={(event) =>
            onChange(
              event.target.checked ? { label: '', formula: { kind: 'fixed', value: 0 } } : null,
            )
          }
        />
        {title}
      </label>
      {line && formula && (
        <div className="settings-charge-fields">
          <input
            placeholder="代碼（例：TC）"
            value={line.label}
            onChange={(event) => onChange({ ...line, label: event.target.value })}
          />
          <select
            value={formula.kind}
            onChange={(event) => setFormula(defaultFormula(event.target.value))}
          >
            {FORMULA_KINDS.map((option) => (
              <option key={option.value} value={option.value}>
                {option.label}
              </option>
            ))}
          </select>

          {formula.kind === 'fixed' && (
            <input
              type="number"
              step="0.01"
              value={formula.value}
              onChange={(event) => setFormula({ kind: 'fixed', value: Number(event.target.value) })}
            />
          )}

          {(formula.kind === 'grossWeight' || formula.kind === 'chargeableWeight') && (
            <input
              type="number"
              step="0.01"
              list="charge-rate-presets"
              value={formula.rate}
              onChange={(event) =>
                setFormula({ kind: formula.kind, rate: Number(event.target.value) })
              }
            />
          )}

          {formula.kind === 'security' && (
            <>
              <input
                type="number"
                step="0.01"
                value={formula.rate}
                onChange={(event) => setFormula({ ...formula, rate: Number(event.target.value) })}
              />
              <label className="settings-check">
                <input
                  type="checkbox"
                  checked={formula.asStatement}
                  onChange={(event) =>
                    setFormula({ ...formula, asStatement: event.target.checked })
                  }
                />
                用金句取代金額
              </label>
              {formula.asStatement && (
                <textarea
                  rows={2}
                  className="settings-statement"
                  value={formula.statement}
                  onChange={(event) => setFormula({ ...formula, statement: event.target.value })}
                />
              )}
            </>
          )}

          {formula.kind === 'text' && (
            <input
              value={formula.value}
              onChange={(event) => setFormula({ kind: 'text', value: event.target.value })}
            />
          )}

          <small className="muted">{describeFormula(formula)}</small>

          {formula.kind === 'fuel' && fuelPreviews && fuelPreviews.length > 0 && (
            <div className="settings-charge-fuel-hint">
              {fuelPreviews.map((text, index) => (
                <span key={`${text}_${index}`}>{text}</span>
              ))}
            </div>
          )}
        </div>
      )}
    </div>
  );
}
