/** Excel serial date conversion and the two date formats used on the MAWB. */

const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);
const DAY_MS = 86_400_000;
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

export function excelSerialToIso(serial: number): string {
  return new Date(EXCEL_EPOCH_UTC + Math.round(serial) * DAY_MS).toISOString().slice(0, 10);
}

export function todayIso(): string {
  const now = new Date();
  const local = new Date(now.getTime() - now.getTimezoneOffset() * 60_000);
  return local.toISOString().slice(0, 10);
}

interface IsoParts {
  day: string;
  month: string;
  year: string;
}

function splitIso(iso: string): IsoParts {
  const [year, month, day] = iso.split('-');
  const monthName = MONTHS[Number(month) - 1] ?? 'Jan';
  return { day, month: monthName, year };
}

/** 2026-10-16 -> "16-Oct-2026" (Requested Flight/Date box). */
export function formatFlightDate(iso: string): string {
  const parts = splitIso(iso);
  return `${parts.day}-${parts.month}-${parts.year}`;
}

/** 2026-10-16 -> "16 Oct 2026" (Executed on date box). */
export function formatExecutedDate(iso: string): string {
  const parts = splitIso(iso);
  return `${parts.day} ${parts.month} ${parts.year}`;
}

/** Accepts Excel serials, Date objects and ISO strings coming from SheetJS. */
export function toIsoDate(value: unknown): string | null {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    const local = new Date(value.getTime() - value.getTimezoneOffset() * 60_000);
    return local.toISOString().slice(0, 10);
  }
  if (typeof value === 'number' && Number.isFinite(value) && value > 20000 && value < 80000) {
    return excelSerialToIso(value);
  }
  if (typeof value === 'string') {
    const trimmed = value.trim();
    const iso = /^(\d{4})-(\d{2})-(\d{2})/u.exec(trimmed);
    if (iso) return `${iso[1]}-${iso[2]}-${iso[3]}`;
    const dmy = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/u.exec(trimmed);
    if (dmy) {
      const day = dmy[1].padStart(2, '0');
      const month = dmy[2].padStart(2, '0');
      return `${dmy[3]}-${month}-${day}`;
    }
  }
  return null;
}
