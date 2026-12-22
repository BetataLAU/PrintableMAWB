import { type ChargeLineRule } from './rules/charges';
import { formatExecutedDate, formatFlightDate, todayIso } from './dates';
import { cbm as formatCbm, money, roundUp1, round2, weightWithK } from './format';
import { formatSuffix } from './mawbNumber';
import { defaultRulesFor } from './settings/resolve';
import { pickTact } from './settings/tact';
import type { MawbRules } from './settings/types';
import { cleanBlockText, cleanPartyText } from './text';
import type { ChargeLine, FlightRow, ListingBlock, MawbDocument, MawbDisplay } from './types';

export interface BuildOptions {
  /** ISO date used for "Executed on" when the airline uses today's date. */
  today?: string;
  /** Rules of the selected template; defaults to the built-in seed settings. */
  rules?: MawbRules;
}

interface ChargeContext {
  chargeable: number;
  /** G.W. printed on the MAWB (listing weight when available). */
  gross: number;
  cbm: number;
  type: string;
  tcRate: { normal: number; bulk: number };
  fuelRate: number | null;
  /** Statements produced by "security surcharge" lines. */
  securityStatements: string[];
  warnings: string[];
}

const EMPTY_LINE: ChargeLine = { label: '', amount: '', value: null };

function resolveWeight(row: FlightRow, listing: ListingBlock | null): number {
  return listing ? listing.totalWeight : row.grossWeight;
}

/** Chargeable weight strategy configured on the template. */
function resolveChargeableWeight(
  row: FlightRow,
  listing: ListingBlock | null,
  mode: MawbRules['chargeableWeight'],
): number {
  const weight = resolveWeight(row, listing);
  const declared = row.chargeableWeight ?? 0;
  if (mode === 'declaredIfHigher') return declared > row.grossWeight ? declared : weight;
  if (mode === 'ceilHalfKg') {
    const max = Math.max(weight, declared);
    return max > 0 ? Math.ceil(max * 2) / 2 : 0;
  }
  return weight;
}

function evaluateCharge(
  rule: ChargeLineRule,
  context: ChargeContext,
): ChargeLine {
  const { formula } = rule;
  switch (formula.kind) {
    case 'fixed':
      return { label: rule.label, amount: money(formula.value), value: formula.value };
    case 'grossWeight': {
      const value = roundUp1(context.gross * formula.rate);
      return { label: rule.label, amount: money(value), value };
    }
    case 'chargeableWeight': {
      const value = roundUp1(context.chargeable * formula.rate);
      return { label: rule.label, amount: money(value), value };
    }
    case 'fuel': {
      if (context.fuelRate === null) {
        context.warnings.push(`其他費用「${rule.label || 'FUEL'}」找不到燃油價格（航司／航班日期）。`);
        return { label: rule.label, amount: '', value: null };
      }
      const value = roundUp1(context.chargeable * context.fuelRate);
      return { label: rule.label, amount: money(value), value };
    }
    case 'security': {
      if (formula.asStatement) {
        const statement = formula.statement.replace(/\{rate\}/gu, String(formula.rate)).trim();
        if (statement) context.securityStatements.push(statement);
        // The sentence replaces the row entirely, so the label is not printed.
        return { ...EMPTY_LINE };
      }
      const value = roundUp1(context.chargeable * formula.rate);
      return { label: rule.label, amount: money(value), value };
    }
    case 'tc': {
      const isBulk = context.type.trim().toUpperCase() === 'B';
      const rate = isBulk ? context.tcRate.bulk : context.tcRate.normal;
      const value = roundUp1(context.chargeable * rate);
      return { label: rule.label, amount: money(value), value };
    }
    case 'text':
      return { label: rule.label, amount: formula.value, value: null };
    case 'manual':
      context.warnings.push(`其他費用「${rule.label}」需要人手輸入（舊版讀取的欄位已不存在）`);
      return { label: rule.label, amount: '', value: null };
    default:
      return { ...EMPTY_LINE };
  }
}

function evaluateCharges(
  rules: (ChargeLineRule | null)[],
  context: ChargeContext,
): ChargeLine[] {
  const lines: ChargeLine[] = [];
  for (let index = 0; index < 3; index += 1) {
    const rule = rules[index] ?? null;
    lines.push(rule ? evaluateCharge(rule, context) : { ...EMPTY_LINE });
  }
  return lines;
}

function sumCharges(lines: ChargeLine[]): number {
  return round2(lines.reduce((total, line) => total + (line.value ?? 0), 0));
}

function buildLoading(listing: ListingBlock | null): string[] {
  if (!listing || listing.lines.length === 0) return [];
  if (listing.lines.length === 1) {
    const line = listing.lines[0];
    if (!line) return [];
    if (line.type.toUpperCase() === 'B') return [];
    const base = `ALL LOADED ONTO ${line.uld} / ${line.contour}`;
    return [line.type.toUpperCase() === 'P' ? `${base} (PREPACK)` : base];
  }
  return listing.lines.map((line) => {
    const unit = line.pieces === 1 ? 'PKG' : 'PKGS';
    return `${line.uld} / ${line.contour} / ${line.pieces} ${unit} / ${line.weight} K`;
  });
}

function buildHandling(row: FlightRow, pieces: number, warnings: string[]): string {
  const handling = cleanBlockText(row.handlingInfo);
  if (handling) return handling;
  warnings.push('Handling Information (S 欄) 為空，已自動生成 TOTAL 行，請確認。');
  return `TOTAL: (${pieces}) PACKAGES ONLY.`;
}


export function buildMawb(
  row: FlightRow,
  listing: ListingBlock | null,
  options: BuildOptions = {},
): MawbDocument {
  const digits = row.mawb;
  const prefix = digits.slice(0, 3);
  const suffix = digits.slice(3);
  const destination = row.destination.trim().toUpperCase();
  const rules = options.rules ?? defaultRulesFor(prefix, destination, row.flightDate);
  if (!rules) throw new Error(`未支援的航空公司 prefix：${prefix}，請先於 rules/carriers.ts 加入`);

  const warnings: string[] = [];

  const checkDigit = Number(suffix.slice(0, 7)) % 7 === Number(suffix.slice(7));
  if (!checkDigit) warnings.push('MAWB 檢查碼 (mod 7) 不正確，請確認提單號。');
  if (!rules.destinationName) warnings.push(`未設定目的站 ${destination} 的名稱與 TACT 費率。`);
  if (!listing) warnings.push('HC HIN LISTING 找不到此 MAWB，ULD／重量／件數改用航班表資料。');
  if (row.chargeableWeight === null && !listing) {
    warnings.push('航班表「計費重量」為空且沒有 LISTING，計費重量以航班表毛重計算。');
  }

  const type = listing?.firstType ?? '';
  const weighed = resolveChargeableWeight(row, listing, rules.chargeableWeight);
  /** TACT selection for this weight (null = no rate, or freight is AS ARRANGED). */
  const tact = rules.freightMode === 'rate' ? pickTact(rules.tact, weighed) : null;
  /** "Charge as 45 kg" raises the chargeable weight printed on the form. */
  const chargeable = tact && tact.chargeWeight > weighed ? tact.chargeWeight : weighed;
  const gross = listing ? listing.totalWeight : row.grossWeight;
  const pieces = listing?.totalPieces ?? row.pieces;
  const handling = buildHandling(row, row.pieces, warnings);

  const rule = rules.charge;
  const context: ChargeContext = {
    chargeable,
    gross,
    cbm: row.cbm,
    type,
    tcRate: rules.tcRate,
    fuelRate: rules.fuelRate,
    securityStatements: [],
    warnings,
  };
  const agentCharges = evaluateCharges(rule.agent, context);
  const carrierCharges = evaluateCharges(rule.carrier, context);
  const securityStatement = context.securityStatements.join('\n');

  const otherTotal = sumCharges([...agentCharges, ...carrierCharges]);
  const rate = tact?.rate ?? null;
  const rateClass = tact?.rateClass ?? rules.rateClass;
  const freightText: string | null =
    rules.freightMode === 'asArranged'
      ? 'AS ARRANGED'
      : rules.freightMode === 'asAgreed'
        ? 'AS AGREED'
        : null;
  if (rate === null && !freightText) {
    warnings.push('此目的站沒有 TACT 費率，運費需人手輸入。');
  }

  const freightAmount = tact ? tact.freight : null;
  const totals = resolveTotals(rules, freightText, freightAmount, otherTotal);

  const bup = /BUP/iu.test(handling) || /BUP/iu.test(row.specialInstructions);
  const notifyRaw = row.notify.trim();
  /** Commodity is printed exactly as the flight plan column says (no HS/battery rewrite). */
  const commodityBase = cleanBlockText(row.commodity);

  if (otherTotal === 0 && (rule.agent.some(Boolean) || rule.carrier.some(Boolean))) {
    warnings.push('其他費用合計為 HKD 0.00，請確認 LISTING 的 TYPE 與 CBM。');
  }
  if (rule.statement) {
    warnings.push('P51 費用聲明位置是依列高推算（樣本沒有此欄），請核對。');
  }

  return {
    mawb: { digits, prefix, suffix },
    flight: {
      no: row.flightNo.trim(),
      dateIso: row.flightDate,
      destination,
      destinationName: rules.destinationName,
      carrierCode: row.flightNo.trim().slice(0, 2),
    },
    origin: { code: rules.origin, city: rules.originCity },
    carrier: {
      name: rules.airlineName,
      issuingCarrier: rules.issuingCarrier,
      iataCode: rules.iataCode,
      iataAccount: rules.iataAccount,
      raCode: rules.raCode,
      signatureName: rules.signatureName,
      signatureCompany: rules.signatureCompany,
    },
    parties: {
      shipper: cleanPartyText(row.shipper),
      consignee: cleanPartyText(row.consignee),
      notifyText: rule.remarkText
        ? rule.remarkText
        : notifyRaw && notifyRaw !== '/'
          ? `CNEE Notify Party:\n${cleanPartyText(notifyRaw)}`
          : '',
    },
    handling,
    chargeStatement: securityStatement ? '' : (rule.statement ?? ''),
    pieces,
    grossWeight: gross,
    chargeableWeight: chargeable,
    rateClass,
    rate,
    freightAmount,
    freightText,
    agentCharges,
    carrierCharges,
    totalOther: totals.other,
    totalOtherText: totals.otherText,
    totalPrepaid: totals.prepaid,
    totalPrepaidText: totals.prepaidText,
    commodity: commodityBase
      ? /CBM/iu.test(commodityBase)
        ? commodityBase
        : `${commodityBase}\n${formatCbm(row.cbm)}CBM`
      : `${formatCbm(row.cbm)}CBM`,
    notations: {
      nvd: rules.nvd,
      declaredValue: rules.declaredValue,
      insurance: rules.insurance,
    },
    statements: {
      prepaid: rules.prepaidStatement,
      ts: rules.tsStatement.replace('{dest}', destination),
      security: securityStatement,
      slac: `(${row.pieces})${bup ? '(BUP)' : ''}`,
      loadingHeading: bup ? 'LOADING INFO:' : '',
      loading: buildLoading(listing),
    },
    executed: {
      dateIso:
        rules.executedDate === 'flightDate' ? row.flightDate : (options.today ?? todayIso()),
      place: rules.executedPlace,
    },
    currency: rules.currency,
    warnings,
  };
}

function resolveTotals(
  rules: MawbRules,
  freightText: string | null,
  freightAmount: number | null,
  otherTotal: number,
): { other: number | null; otherText: string | null; prepaid: number | null; prepaidText: string | null } {
  const prepaid = round2((freightAmount ?? 0) + otherTotal);
  if (freightText === 'AS AGREED' || rules.otherChargesMode === 'asAgreed') {
    return { other: null, otherText: 'AS AGREED', prepaid: null, prepaidText: 'AS AGREED' };
  }
  if (rules.otherChargesMode === 'asArranged') {
    return { other: null, otherText: 'AS ARRANGED', prepaid: null, prepaidText: 'AS ARRANGED' };
  }
  if (freightText === 'AS ARRANGED') {
    return { other: otherTotal, otherText: null, prepaid: null, prepaidText: 'AS ARRANGED' };
  }
  return { other: otherTotal, otherText: null, prepaid, prepaidText: null };
}

/** Turns the structured document into the exact strings drawn on the form. */
export function buildDisplay(doc: MawbDocument): MawbDisplay {
  const suffix = formatSuffix(doc.mawb.suffix);
  const prefixed = `${doc.mawb.prefix} -`;
  const moneyOrText = (value: number | null, text: string | null): string =>
    text ?? money(value ?? 0);

  const agent = (index: number) => doc.agentCharges[index] ?? { label: '', amount: '' };
  const carrier = (index: number) => doc.carrierCharges[index] ?? { label: '', amount: '' };

  return {
    prefix: doc.mawb.prefix,
    originTop: doc.origin.code,
    suffixTop: suffix,
    prefixTopRight: prefixed,
    suffixTopRight: suffix,
    prefixBottom: prefixed,
    suffixBottom: suffix,
    shipper: doc.parties.shipper,
    consignee: doc.parties.consignee,
    notify: doc.parties.notifyText,
    carrierName: doc.carrier.name,
    prepaidStatement: doc.statements.prepaid,
    issuingCarrier: doc.carrier.issuingCarrier,
    iataCode: doc.carrier.iataCode,
    originCity: doc.origin.city,
    destCode: doc.flight.destination,
    carrierCode: doc.flight.carrierCode,
    currency: doc.currency,
    wtPpd: 'PP',
    otherPpd: 'PP',
    nvd: doc.notations.nvd,
    declaredValue: doc.notations.declaredValue,
    insurance: doc.notations.insurance,
    destName: doc.flight.destinationName,
    flightNo: doc.flight.no,
    flightDate: formatFlightDate(doc.flight.dateIso),
    handling: doc.handling,
    pieces: String(doc.pieces),
    grossWeight: weightWithK(doc.grossWeight),
    rateClass: doc.rateClass,
    chargeableWeight: weightWithK(doc.chargeableWeight ?? 0),
    rate: doc.rate === null ? '' : money(doc.rate),
    freightTotal: moneyOrText(doc.freightAmount, doc.freightText),
    commodity: doc.commodity,
    tsStatement: doc.statements.ts,
    slac: doc.statements.slac,
    loadingHeading: doc.statements.loadingHeading,
    loading: doc.statements.loading.join('\n'),
    chargeStatement: doc.chargeStatement,
    securityStatement: doc.statements.security,
    agent1Label: agent(0).label,
    agent1Amount: agent(0).amount,
    agent2Label: agent(1).label,
    agent2Amount: agent(1).amount,
    agent3Label: agent(2).label,
    agent3Amount: agent(2).amount,
    carrier1Label: carrier(0).label,
    carrier1Amount: carrier(0).amount,
    carrier2Label: carrier(1).label,
    carrier2Amount: carrier(1).amount,
    carrier3Label: carrier(2).label,
    carrier3Amount: carrier(2).amount,
    freightage: moneyOrText(doc.freightAmount, doc.freightText),
    totalOther: moneyOrText(doc.totalOther, doc.totalOtherText),
    totalPrepaid: moneyOrText(doc.totalPrepaid, doc.totalPrepaidText),
    signatureName: doc.carrier.signatureName,
    signatureCompany: doc.carrier.signatureCompany,
    executedDate: formatExecutedDate(doc.executed.dateIso),
    executedPlace: doc.executed.place,
    raCode: doc.carrier.raCode,
  };
}

