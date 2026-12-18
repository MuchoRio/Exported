import type { CellScalar } from '../types/workbook.ts';

const BUILTIN_NUM_FMTS: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00',
  9: '0%', 10: '0.00%', 11: '0.00E+00',
  14: 'yyyy-mm-dd', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy',
  18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss',
  22: 'yyyy-mm-dd hh:mm', 37: '#,##0;(#,##0)', 38: '#,##0;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  44: '"$"#,##0.00', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 49: '@',
};

const EN_MONTHS_LONG = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];
const EN_MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const EN_DAYS_LONG = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const EN_DAYS_SHORT = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

const ID_MONTHS_LONG = [
  'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
  'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember',
];
const ID_MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Ags', 'Sep', 'Okt', 'Nov', 'Des'];
const ID_DAYS_LONG = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
const ID_DAYS_SHORT = ['Min', 'Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab'];

export function getBuiltinNumFmt(numFmtId: number): string {
  return BUILTIN_NUM_FMTS[numFmtId] ?? 'General';
}

function stripFormatNoise(fmt: string): string {
  return fmt
    .split(';')[0]
    ?.replace(/"[^"]*"/g, '')
    .replace(/\[[^\]]*\]/g, '')
    .replace(/\\(.)/g, '$1') ?? '';
}

export function isTimeOnlyFormat(numFmt?: string, numFmtId?: number): boolean {
  if (numFmtId !== undefined && ((numFmtId >= 18 && numFmtId <= 21) || (numFmtId >= 45 && numFmtId <= 47))) {
    return true;
  }
  if (!numFmt) return false;
  const cleaned = stripFormatNoise(numFmt).toLowerCase();
  const hasTime = /[hs]/.test(cleaned);
  const hasDate = /[yd]/.test(cleaned) || cleaned.includes('mmm');
  return hasTime && !hasDate;
}

export function isDateFormat(numFmt?: string, numFmtId?: number): boolean {
  if (numFmtId !== undefined && ((numFmtId >= 14 && numFmtId <= 22) || (numFmtId >= 45 && numFmtId <= 47))) {
    return true;
  }
  if (!numFmt) return false;
  const cleaned = stripFormatNoise(numFmt).toLowerCase();
  return /[ymdhs]/.test(cleaned) && !cleaned.includes('0') && !cleaned.includes('#');
}

export function excelSerialToDate(serial: number): Date {
  // Excel 1900 date system includes non-existent 1900-02-29 (serial 60)
  const adjusted = serial > 60 ? serial - 1 : serial;
  const utcMs = Date.UTC(1899, 11, 31) + Math.round(adjusted * 86400 * 1000);
  return new Date(utcMs);
}

function formatExcelTimeOnly(serial: number, fmt: string): string {
  const frac = ((serial % 1) + 1) % 1;
  const totalSecs = Math.round(frac * 86400) % 86400;
  const hh24 = Math.floor(totalSecs / 3600);
  const mm = Math.floor((totalSecs % 3600) / 60);
  const ss = totalSecs % 60;
  const pad = (v: number) => String(v).padStart(2, '0');
  const cleaned = stripFormatNoise(fmt);
  const is12h = /am\/pm|a\/p/i.test(cleaned);
  const hasSeconds = /s/i.test(cleaned);
  const padH = /\bhh\b/i.test(cleaned);

  if (is12h) {
    const ampm = hh24 >= 12 ? 'PM' : 'AM';
    const hh12 = hh24 % 12 || 12;
    const hStr = padH ? pad(hh12) : String(hh12);
    return `${hStr}:${pad(mm)}${hasSeconds ? `:${pad(ss)}` : ''} ${ampm}`;
  }
  const hStr = padH ? pad(hh24) : String(hh24);
  return `${hStr}:${pad(mm)}${hasSeconds ? `:${pad(ss)}` : ''}`;
}

export function formatExcelDate(serial: number, fmt: string): string {
  if (isTimeOnlyFormat(fmt)) {
    return formatExcelTimeOnly(serial, fmt);
  }
  const date = excelSerialToDate(serial);
  if (Number.isNaN(date.getTime())) return String(serial);

  const isId = /\[[^\]]*(421|id-id)[^\]]*\]/i.test(fmt);
  const monthsLong = isId ? ID_MONTHS_LONG : EN_MONTHS_LONG;
  const monthsShort = isId ? ID_MONTHS_SHORT : EN_MONTHS_SHORT;
  const daysLong = isId ? ID_DAYS_LONG : EN_DAYS_LONG;
  const daysShort = isId ? ID_DAYS_SHORT : EN_DAYS_SHORT;

  const y = date.getUTCFullYear();
  const m = date.getUTCMonth();
  const d = date.getUTCDate();
  const w = date.getUTCDay();
  const hh = date.getUTCHours();
  const mm = date.getUTCMinutes();
  const ss = date.getUTCSeconds();
  const pad = (v: number) => String(v).padStart(2, '0');

  const pattern = (fmt.split(';')[0] ?? 'yyyy-mm-dd')
    .replace(/\[[^\]]*\]/g, '')
    .replace(/\\(.)/g, '$1')
    .trim();

  if (!pattern || pattern === 'General') {
    return `${y}-${pad(m + 1)}-${pad(d)}`;
  }

  let seenHour = false;
  const tokenRe = /(yyyy|yy|dddd|ddd|dd|d|mmmm|mmm|mm|m|hh|h|ss|s|"[^"]*")/gi;
  return pattern.replace(tokenRe, (tok) => {
    if (tok.startsWith('"')) return tok.slice(1, -1);
    const low = tok.toLowerCase();
    if (low === 'yyyy') return String(y);
    if (low === 'yy') return String(y).slice(-2);
    if (low === 'dddd') return daysLong[w] ?? '';
    if (low === 'ddd') return daysShort[w] ?? '';
    if (low === 'dd') return pad(d);
    if (low === 'd') return String(d);
    if (low === 'mmmm') return monthsLong[m] ?? '';
    if (low === 'mmm') return monthsShort[m] ?? '';
    if (low === 'hh') { seenHour = true; return pad(hh); }
    if (low === 'h') { seenHour = true; return String(hh); }
    if (low === 'ss') return pad(ss);
    if (low === 's') return String(ss);
    if (low === 'mm') {
      if (seenHour) { seenHour = false; return pad(mm); }
      return pad(m + 1);
    }
    if (low === 'm') {
      if (seenHour) { seenHour = false; return String(mm); }
      return String(m + 1);
    }
    return tok;
  });
}

function extractCurrencyPrefix(fmt: string): string {
  const bracketCurrency = /\[\$([^-\]]+)/.exec(fmt);
  if (bracketCurrency && bracketCurrency[1]) return `${bracketCurrency[1]} `;
  const quoted = /"([^"]+)"/.exec(fmt);
  if (quoted && quoted[1]) return `${quoted[1]} `;
  if (fmt.includes('Rp')) return 'Rp ';
  if (fmt.includes('$')) return '$';
  if (fmt.includes('€')) return 'EUR ';
  if (fmt.includes('£')) return 'GBP ';
  return '';
}

function formatNumericValue(num: number, numFmt?: string): string {
  const fmt = (numFmt ?? 'General').split(';')[0] ?? 'General';
  if (!fmt || fmt === 'General' || fmt === '@') {
    return Number.isInteger(num) ? String(num) : String(Number(num.toFixed(6)));
  }
  if (isTimeOnlyFormat(fmt)) return formatExcelTimeOnly(num, fmt);
  if (isDateFormat(fmt)) return formatExcelDate(num, fmt);

  const cleanFmt = fmt.replace(/"[^"]*"|\[[^\]]*\]/g, '');
  if (cleanFmt.includes('%')) {
    const pct = num * 100;
    const decMatch = /\.([0#]+)/.exec(cleanFmt);
    return `${pct.toFixed(decMatch?.[1]?.length ?? 0)}%`;
  }

  const decMatch = /\.([0#]+)/.exec(cleanFmt);
  const decimals = decMatch?.[1]?.length ?? 0;
  const useGrouping = cleanFmt.includes(',');
  const currency = extractCurrencyPrefix(fmt);
  const isNegative = num < 0;
  const absVal = Math.abs(num);

  const formattedNum = absVal.toLocaleString('en-US', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
    useGrouping,
  });

  const accountingParens = fmt.includes('(') && fmt.includes(')');
  if (isNegative && accountingParens) return `${currency}(${formattedNum})`;
  return `${isNegative ? '-' : ''}${currency}${formattedNum}`;
}

export function formatCellValue(value: CellScalar, numFmt?: string, numFmtId?: number): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'string') return value;
  if (!Number.isFinite(value)) return '#NUM!';
  const resolvedFmt = numFmt ?? (numFmtId !== undefined ? getBuiltinNumFmt(numFmtId) : 'General');
  if (isTimeOnlyFormat(resolvedFmt, numFmtId)) return formatExcelTimeOnly(value, resolvedFmt);
  if (isDateFormat(resolvedFmt, numFmtId)) return formatExcelDate(value, resolvedFmt);
  return formatNumericValue(value, resolvedFmt);
}
