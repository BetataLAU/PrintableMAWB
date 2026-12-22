/**
 * Validation for the editable settings (used by PUT /api/settings and import).
 * Messages are shown as-is in the settings page, so keep them user friendly.
 */

import { TACT_FIELDS, hasTactRate } from './tact';

const PREFIX = /^\d{3}$/u;
const AIRLINE_CODE = /^[A-Z0-9]{2}$/u;
const DEST_CODE = /^[A-Z]{3}$/u;
const COUNTRY = /^[A-Z]{2}$/u;
const CURRENCY = /^[A-Z]{3}$/u;
const MAX_CHARGE_LINES = 3;

export interface ValidationResult {
  errors: string[];
  warnings: string[];
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function isText(value: unknown): value is string {
  return typeof value === 'string';
}

function isNumber(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value);
}

function text(value: unknown, path: string, errors: string[], allowEmpty = false): void {
  if (!isText(value)) {
    errors.push(`${path} 必須是文字`);
    return;
  }
  if (!allowEmpty && value.trim() === '') errors.push(`${path} 不可空白`);
}

const TACT_LABELS = new Map<string, string>(TACT_FIELDS.map((field) => [field.key, field.label]));

/** Every filled break must be a positive number; unknown keys are rejected. */
function validateTactRates(value: unknown, path: string, errors: string[]): void {
  if (!isRecord(value)) {
    errors.push(`${path} 格式不正確`);
    return;
  }
  for (const [key, rate] of Object.entries(value)) {
    const label = TACT_LABELS.get(key);
    if (!label) {
      errors.push(`${path} 有不支援的等級 ${key}`);
      continue;
    }
    if (!isNumber(rate) || rate <= 0) errors.push(`${path} 的 ${label} 必須大於 0`);
  }
}

function validateFormula(formula: unknown, path: string, errors: string[]): void {
  if (!isRecord(formula)) {
    errors.push(`${path} 缺少計算公式`);
    return;
  }
  switch (formula.kind) {
    case 'fixed':
      if (!isNumber(formula.value)) errors.push(`${path} 固定金額必須是數字`);
      break;
    case 'grossWeight':
    case 'chargeableWeight':
      if (!isNumber(formula.rate)) errors.push(`${path} 費率必須是數字`);
      break;
    case 'fuel':
      break;
    case 'security':
      if (!isNumber(formula.rate)) errors.push(`${path} 費率必須是數字`);
      if (!isText(formula.statement)) errors.push(`${path} 金句內容必須是文字`);
      if (typeof formula.asStatement !== 'boolean') {
        errors.push(`${path} 金句開關必須是 true/false`);
      }
      break;
    case 'text':
      text(formula.value, `${path} 文字內容`, errors);
      break;
    case 'tc':
    case 'manual':
      break;
    default:
      errors.push(`${path} 公式類型不支援：${String((formula as { kind?: unknown }).kind)}`);
  }
}

function validateChargeLines(value: unknown, path: string, errors: string[]): void {
  if (!Array.isArray(value)) {
    errors.push(`${path} 必須是陣列`);
    return;
  }
  if (value.length > MAX_CHARGE_LINES) errors.push(`${path} 最多 ${MAX_CHARGE_LINES} 行`);
  value.forEach((line: unknown, index: number) => {
    if (line === null || line === undefined) return;
    if (!isRecord(line)) {
      errors.push(`${path}[${index}] 格式不正確`);
      return;
    }
    text(line.label, `${path}[${index}] 代碼`, errors, true);
    validateFormula(line.formula, `${path}[${index}]`, errors);
  });
}

function validateChargeProfiles(value: unknown, errors: string[]): void {
  if (!isRecord(value)) {
    errors.push('chargeProfiles 必須是物件');
    return;
  }
  for (const [id, profile] of Object.entries(value)) {
    const path = `費用組合 ${id}`;
    if (!isRecord(profile)) {
      errors.push(`${path} 格式不正確`);
      continue;
    }
    text(profile.label, `${path} 名稱`, errors);
    validateChargeLines(profile.agent, `${path} Agent`, errors);
    validateChargeLines(profile.carrier, `${path} Carrier`, errors);
    if (profile.statement !== undefined) text(profile.statement, `${path} P51 聲明`, errors, true);
    if (profile.remarkText !== undefined) text(profile.remarkText, `${path} A40 備註`, errors, true);
  }
}

export function validateSettings(value: unknown): ValidationResult {
  const errors: string[] = [];
  const warnings: string[] = [];
  if (!isRecord(value)) return { errors: ['設定格式不正確'], warnings };

  const airlines = value.airlines;
  const carriers = value.issuingCarriers;
  const templates = value.templates;
  const profiles = value.chargeProfiles;
  const destinations = value.destinations;

  if (!isRecord(airlines)) errors.push('airlines 必須是物件');
  if (!isRecord(carriers)) errors.push('issuingCarriers 必須是物件');
  if (!isRecord(templates)) errors.push('templates 必須是物件');
  if (isRecord(profiles)) validateChargeProfiles(profiles, errors);
  else errors.push('chargeProfiles 必須是物件');

  if (isRecord(airlines)) {
    for (const [prefix, airline] of Object.entries(airlines)) {
      const path = `航空公司 ${prefix}`;
      if (!isRecord(airline)) {
        errors.push(`${path} 格式不正確`);
        continue;
      }
      if (!PREFIX.test(prefix)) errors.push(`${path} prefix 必須是 3 位數字（例：065）`);
      if (airline.code !== '' && !(isText(airline.code) && AIRLINE_CODE.test(airline.code))) {
        errors.push(`${path} 2 碼代號必須是 0 或 2 位大寫英數（例：QR）`);
      }
      text(airline.name, `${path} 名稱`, errors);
      text(airline.address, `${path} 地址`, errors, true);
      text(airline.defaultTemplate, `${path} 預設模板`, errors, true);
      if (typeof airline.enabled !== 'boolean') errors.push(`${path} 啟用狀態必須是 true/false`);
    }
  }

  if (isRecord(carriers)) {
    for (const [id, carrier] of Object.entries(carriers)) {
      const path = `簽發代理 ${id}`;
      if (!isRecord(carrier)) {
        errors.push(`${path} 格式不正確`);
        continue;
      }
      text(carrier.name, `${path} 公司名`, errors);
      text(carrier.city, `${path} 城市`, errors, true);
      text(carrier.raCode, `${path} RA code`, errors, true);
      text(carrier.signatureName, `${path} 簽名人`, errors, true);
    }
  }

  if (isRecord(templates)) {
    for (const [id, template] of Object.entries(templates)) {
      const path = `模板 ${id}`;
      if (!isRecord(template)) {
        errors.push(`${path} 格式不正確`);
        continue;
      }
      if (template.id !== id) errors.push(`${path} id 與鍵值不一致`);
      text(template.label, `${path} 名稱`, errors);
      text(template.shortName, `${path} 短名`, errors, true);
      text(template.alias, `${path} 別名`, errors, true);
      if (!isText(template.prefix) || !isRecord(airlines) || !isRecord(airlines[template.prefix])) {
        errors.push(`${path} 航空公司不存在`);
      }
      if (
        !isText(template.issuingCarrier) ||
        !isRecord(carriers) ||
        !isRecord(carriers[template.issuingCarrier])
      ) {
        errors.push(`${path} 簽發代理不存在`);
      }
      if (
        !isText(template.chargeProfile) ||
        !isRecord(profiles) ||
        !isRecord(profiles[template.chargeProfile])
      ) {
        errors.push(`${path} 費用組合不存在`);
      }
      text(template.iataCode, `${path} IATA agent code`, errors, true);
      text(template.accountNo, `${path} Account No`, errors, true);
      text(template.raCode, `${path} RA code`, errors, true);
      text(template.signatureName, `${path} 簽名人`, errors, true);
      text(template.signatureCompany, `${path} 簽名公司`, errors, true);
      if (!['rate', 'asArranged', 'asAgreed'].includes(String(template.freightMode))) {
        errors.push(`${path} 運費模式不支援`);
      }
      if (!['amount', 'asArranged', 'asAgreed'].includes(String(template.otherChargesMode))) {
        errors.push(`${path} 其他費用模式不支援`);
      }
      if (
        !['listing', 'declaredIfHigher', 'ceilHalfKg'].includes(String(template.chargeableWeight))
      ) {
        errors.push(`${path} 計費重量規則不支援`);
      }
      if (!['flightDate', 'today'].includes(String(template.executedDate))) {
        errors.push(`${path} 執行日期規則不支援`);
      }
      if (
        !isRecord(template.tcRate) ||
        !isNumber(template.tcRate.normal) ||
        !isNumber(template.tcRate.bulk)
      ) {
        errors.push(`${path} TC 費率必須是數字`);
      }
      if (isRecord(template.rateOverrides)) {
        for (const [code, overrides] of Object.entries(template.rateOverrides)) {
          if (!DEST_CODE.test(code)) errors.push(`${path} 費率覆寫 ${code} 必須是 3 個大寫字母`);
          validateTactRates(overrides, `${path} 費率覆寫 ${code}`, errors);
          if (isRecord(overrides) && !hasTactRate(overrides)) {
            warnings.push(`${path} 費率覆寫 ${code} 沒有填任何費率，會沿用 IATA 費率`);
          }
        }
      } else {
        errors.push(`${path} 費率覆寫格式不正確`);
      }
      if (
        template.currency !== '' &&
        !(isText(template.currency) && CURRENCY.test(template.currency))
      ) {
        errors.push(`${path} 幣別必須是 0 或 3 個大寫字母`);
      }
      if (typeof template.enabled !== 'boolean') errors.push(`${path} 啟用狀態必須是 true/false`);
    }
  }

  if (isRecord(destinations)) {
    for (const [code, destination] of Object.entries(destinations)) {
      if (!DEST_CODE.test(code)) errors.push(`目的站 ${code} 必須是 3 個大寫字母`);
      if (!isRecord(destination)) {
        errors.push(`目的站 ${code} 格式不正確`);
        continue;
      }
      text(destination.name, `目的站 ${code} 名稱`, errors);
      if (!['short', 'medium', 'long'].includes(String(destination.haul))) {
        errors.push(`目的站 ${code} 航程別必須是 short / medium / long`);
      }
      if (
        destination.country !== undefined &&
        destination.country !== '' &&
        !(isText(destination.country) && COUNTRY.test(destination.country))
      ) {
        errors.push(`目的站 ${code} 國別必須是 0 或 2 個大寫字母`);
      }
    }
  } else {
    errors.push('destinations 必須是物件');
  }

  const fuel = value.fuel;
  if (!Array.isArray(fuel)) {
    errors.push('fuel 必須是陣列');
  } else {
    fuel.forEach((row: unknown, index: number) => {
      const path = `燃油價格第 ${index + 1} 列`;
      if (!isRecord(row)) {
        errors.push(`${path} 格式不正確`);
        return;
      }
      if (!isText(row.airline) || !isRecord(airlines) || !isRecord(airlines[row.airline])) {
        errors.push(`${path} 航空公司不存在`);
      }
      if (!isText(row.effectiveFrom) || !/^\d{4}-\d{2}-\d{2}$/u.test(row.effectiveFrom)) {
        errors.push(`${path} 生效日期必須是 YYYY-MM-DD`);
      }
      if (!isNumber(row.shortHaul) || row.shortHaul < 0) errors.push(`${path} 短程費率必須是 0 或以上`);
      if (!isNumber(row.mediumHaul) || row.mediumHaul < 0) {
        errors.push(`${path} 中程費率必須是 0 或以上`);
      }
      if (!isNumber(row.longHaul) || row.longHaul < 0) errors.push(`${path} 長程費率必須是 0 或以上`);
      // Optional row lock: `true` = 可修改, omitted = 已鎖 (saving strips it).
      if (row.editable !== undefined && typeof row.editable !== 'boolean') {
        errors.push(`${path} 鎖定狀態必須是 true/false`);
      }
    });
  }

  const rates = value.rates;
  if (!isRecord(rates) || !isRecord(rates.iata)) {
    errors.push('rates.iata 必須是物件');
  } else {
    for (const [code, tact] of Object.entries(rates.iata)) {
      if (!DEST_CODE.test(code)) errors.push(`IATA 費率 ${code} 必須是 3 個大寫字母`);
      validateTactRates(tact, `IATA 費率 ${code}`, errors);
    }
  }
  // Optional: older files have no lock map (migration fills it in). Missing = 已鎖.
  if (isRecord(rates) && rates.editable !== undefined) {
    if (!isRecord(rates.editable)) {
      errors.push('rates.editable 必須是物件');
    } else {
      for (const [code, editable] of Object.entries(rates.editable)) {
        if (!DEST_CODE.test(code)) errors.push(`費率鎖定 ${code} 必須是 3 個大寫字母`);
        if (typeof editable !== 'boolean') errors.push(`費率鎖定 ${code} 必須是 true/false`);
      }
    }
  }
  if (isRecord(rates) && rates.pending !== undefined) {
    if (!Array.isArray(rates.pending)) {
      errors.push('rates.pending 必須是陣列');
    } else {
      rates.pending.forEach((row: unknown, index: number) => {
        const path = `TACT 匯入第 ${index + 1} 筆`;
        if (!isRecord(row)) {
          errors.push(`${path} 格式不正確`);
          return;
        }
        text(row.id, `${path} id`, errors);
        text(row.name, `${path} 城市`, errors);
        if (row.country !== '' && !(isText(row.country) && /^[A-Z]{2}$/u.test(row.country))) {
          errors.push(`${path} 國別必須是 0 或 2 個大寫字母`);
        }
        validateTactRates(row.rates, `${path} 費率`, errors);
      });
    }
  }

  const defaults = value.defaults;
  if (!isRecord(defaults)) {
    errors.push('defaults 必須是物件');
  } else {
    text(defaults.currency, '預設幣別', errors);
    text(defaults.origin, '預設起運站', errors);
    text(defaults.originCity, '預設起運城市', errors);
    text(defaults.executedPlace, '預設簽發地', errors);
    text(defaults.rateClass, '預設 Rate class', errors);
    text(defaults.nvd, 'N.V.D. 文字', errors, true);
    text(defaults.declaredValue, 'Declared value 文字', errors, true);
    text(defaults.insurance, 'Insurance 文字', errors, true);
    text(defaults.prepaidStatement, '預付聲明', errors, true);
    text(defaults.tsStatement, 'T/S 字串', errors, true);
    if (isText(defaults.tsStatement) && !defaults.tsStatement.includes('{dest}')) {
      warnings.push('T/S 字串沒有 {dest} 佔位符，將不會印出目的站');
    }
  }

  return { errors, warnings };
}
