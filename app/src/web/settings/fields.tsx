/** Small labelled inputs shared by every settings tab. */

import { useEffect, useState, type ReactNode } from 'react';
import { formatDecimal, sanitizeDecimal } from '../../shared/decimal';

interface FieldProps {
  label: string;
  hint?: string;
  /** Takes a whole grid row; use it for long printed text such as name/address. */
  wide?: boolean;
  children: ReactNode;
}

export function Field({ label, hint, wide, children }: FieldProps): JSX.Element {
  return (
    <label className={wide ? 'settings-field settings-wide' : 'settings-field'}>
      <span>{label}</span>
      {children}
      {hint && <small className="muted">{hint}</small>}
    </label>
  );
}

interface TextProps {
  label: string;
  value: string;
  onChange: (value: string) => void;
  placeholder?: string;
  hint?: string;
  mono?: boolean;
  /** Takes a whole grid row (wider input). */
  wide?: boolean;
}

export function TextField({
  label,
  value,
  onChange,
  placeholder,
  hint,
  mono,
  wide,
}: TextProps): JSX.Element {
  return (
    <Field label={label} hint={hint} wide={wide}>
      <input
        type="text"
        className={mono ? 'mono' : undefined}
        value={value}
        placeholder={placeholder}
        onChange={(event) => onChange(event.target.value)}
      />
    </Field>
  );
}

interface TextAreaProps extends TextProps {
  rows?: number;
}

export function TextAreaField({
  label,
  value,
  onChange,
  placeholder,
  hint,
  rows = 3,
  wide,
}: TextAreaProps): JSX.Element {
  return (
    <Field label={label} hint={hint} wide={wide}>
      <textarea
        rows={rows}
        value={value}
        placeholder={placeholder}
        onChange={(event) => onChange(event.target.value)}
      />
    </Field>
  );
}

interface NumberProps {
  label: string;
  value: number;
  onChange: (value: number) => void;
  step?: number;
  min?: number;
  hint?: string;
}

export function NumberField({ label, value, onChange, step = 0.01, min, hint }: NumberProps): JSX.Element {
  return (
    <Field label={label} hint={hint}>
      <input
        type="number"
        step={step}
        min={min}
        value={Number.isFinite(value) ? String(value) : ''}
        onChange={(event) => onChange(event.target.value === '' ? 0 : Number(event.target.value))}
      />
    </Field>
  );
}

interface DecimalInputProps {
  value: number;
  onChange: (value: number) => void;
  ariaLabel: string;
  className?: string;
  placeholder?: string;
  disabled?: boolean;
  /** Digits after the decimal point (default 2 → 0.01 precision). */
  decimals?: number;
}

/**
 * Rate input that keeps the typed text instead of echoing the number: typing
 * `04.23` shows `4.23` right away, and blurring shows the committed value.
 */
export function DecimalInput({
  value,
  onChange,
  ariaLabel,
  className,
  placeholder,
  disabled,
  decimals = 2,
}: DecimalInputProps): JSX.Element {
  const [draft, setDraft] = useState(() => formatDecimal(value, decimals));
  const [editing, setEditing] = useState(false);

  // Outside changes (save / lock / import) only apply while the user is not typing here.
  useEffect(() => {
    if (!editing) setDraft(formatDecimal(value, decimals));
  }, [value, decimals, editing]);

  const handleChange = (raw: string): void => {
    const clean = sanitizeDecimal(raw, decimals);
    setDraft(clean);
    const parsed = Number(clean);
    onChange(Number.isFinite(parsed) ? parsed : 0);
  };

  return (
    <input
      type="text"
      inputMode="decimal"
      className={className}
      value={draft}
      disabled={disabled}
      aria-label={ariaLabel}
      placeholder={placeholder}
      onFocus={() => setEditing(true)}
      onBlur={() => setEditing(false)}
      onChange={(event) => handleChange(event.target.value)}
      onKeyDown={(event) => {
        if (event.key === 'Enter') event.currentTarget.blur();
      }}
    />
  );
}

export interface Option {
  value: string;
  label: string;
}

interface SelectProps {
  label: string;
  value: string;
  options: Option[];
  onChange: (value: string) => void;
  hint?: string;
}

export function SelectField({ label, value, options, onChange, hint }: SelectProps): JSX.Element {
  return (
    <Field label={label} hint={hint}>
      <select value={value} onChange={(event) => onChange(event.target.value)}>
        {options.map((option) => (
          <option key={option.value} value={option.value}>
            {option.label}
          </option>
        ))}
      </select>
    </Field>
  );
}

interface CheckboxProps {
  label: string;
  checked: boolean;
  onChange: (checked: boolean) => void;
}

export function CheckboxField({ label, checked, onChange }: CheckboxProps): JSX.Element {
  return (
    <label className="settings-check">
      <input type="checkbox" checked={checked} onChange={(event) => onChange(event.target.checked)} />
      {label}
    </label>
  );
}

interface CodeInputProps {
  value: string;
  /** Returns true when the parent accepted the change; false reverts the draft. */
  onCommit: (next: string) => boolean;
  placeholder?: string;
  ariaLabel: string;
  /** 3 for a destination code, 2 for a country code. */
  maxLength?: number;
}

/** Short upper-case code: commits on blur / Enter, Esc reverts. */
export function CodeInput({
  value,
  onCommit,
  placeholder = 'STN',
  ariaLabel,
  maxLength = 3,
}: CodeInputProps): JSX.Element {
  const [draft, setDraft] = useState(value);
  useEffect(() => setDraft(value), [value]);

  const commit = (): void => {
    const next = draft.trim().toUpperCase();
    if (next === value) {
      setDraft(value);
      return;
    }
    if (!onCommit(next)) setDraft(value);
  };

  return (
    <input
      type="text"
      className="settings-dest-input mono"
      maxLength={maxLength}
      placeholder={placeholder}
      aria-label={ariaLabel}
      value={draft}
      onChange={(event) => setDraft(event.target.value.toUpperCase())}
      onBlur={commit}
      onKeyDown={(event) => {
        if (event.key === 'Enter') {
          event.preventDefault();
          commit();
          event.currentTarget.blur();
        }
        if (event.key === 'Escape') {
          setDraft(value);
          event.currentTarget.blur();
        }
      }}
    />
  );
}

interface SectionProps {
  title: string;
  hint?: string;
  children: ReactNode;
}

export function Section({ title, hint, children }: SectionProps): JSX.Element {
  return (
    <section className="settings-section">
      <h3>{title}</h3>
      {hint && <p className="muted small">{hint}</p>}
      <div className="settings-grid">{children}</div>
    </section>
  );
}
