import type { CellScalar } from '../types/workbook.ts';
import { excelSerialToDate, formatCellValue } from './xlsxNumberFormat.ts';

export class FormulaError extends Error {
  readonly code: string;
  constructor(code: string) {
    super(code);
    this.code = code;
  }
}

export function toNum(v: CellScalar): number {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v === null || v === '') return 0;
  const parsed = Number(v);
  if (Number.isNaN(parsed)) throw new FormulaError('#VALUE!');
  return parsed;
}

export function toText(v: CellScalar): string {
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}

function toBool(v: CellScalar): boolean {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (typeof v === 'string') {
    const low = v.trim().toLowerCase();
    if (low === 'true') return true;
    if (low === 'false' || low === '') return false;
    const n = Number(v);
    return !Number.isNaN(n) && n !== 0;
  }
  return false;
}

export function matchCriteria(cellVal: CellScalar, criteria: CellScalar): boolean {
  if (typeof criteria === 'string') {
    const trimmed = criteria.trim();
    const cmpMatch = /^(<=|>=|<>|<|>|=)(.*)$/.exec(trimmed);
    if (cmpMatch) {
      const op = cmpMatch[1];
      const rhsRaw = (cmpMatch[2] ?? '').trim();
      const rhsNum = Number(rhsRaw);
      const lhsNum = typeof cellVal === 'number' ? cellVal : Number(cellVal);
      if (!Number.isNaN(rhsNum) && !Number.isNaN(lhsNum) && cellVal !== null && cellVal !== '') {
        if (op === '<=') return lhsNum <= rhsNum;
        if (op === '>=') return lhsNum >= rhsNum;
        if (op === '<>') return lhsNum !== rhsNum;
        if (op === '<') return lhsNum < rhsNum;
        if (op === '>') return lhsNum > rhsNum;
        return lhsNum === rhsNum;
      }
      const lhsStr = toText(cellVal).toLowerCase();
      const rhsStr = rhsRaw.toLowerCase();
      if (op === '<>') return lhsStr !== rhsStr;
      if (op === '=') return lhsStr === rhsStr;
      return false;
    }
    return toText(cellVal).toLowerCase() === trimmed.toLowerCase();
  }
  return cellVal === criteria;
}

export function executeBuiltinFunction(name: string, args: CellScalar[][]): CellScalar {
  const upper = name.toUpperCase();
  const flatNums = args.flat().filter((v): v is number => typeof v === 'number' && Number.isFinite(v));
  const flatAll = args.flat();

  switch (upper) {
    case 'SUM': return flatNums.reduce((a, b) => a + b, 0);
    case 'AVERAGE': {
      if (flatNums.length === 0) throw new FormulaError('#DIV/0!');
      return flatNums.reduce((a, b) => a + b, 0) / flatNums.length;
    }
    case 'COUNT': return flatNums.length;
    case 'COUNTA': return flatAll.filter((v) => v !== null && v !== '').length;
    case 'MIN': return flatNums.length ? Math.min(...flatNums) : 0;
    case 'MAX': return flatNums.length ? Math.max(...flatNums) : 0;
    case 'ABS': return Math.abs(toNum(flatAll[0] ?? 0));
    case 'SQRT': {
      const n = toNum(flatAll[0] ?? 0);
      if (n < 0) throw new FormulaError('#NUM!');
      return Math.sqrt(n);
    }
    case 'POWER': return Math.pow(toNum(args[0]?.[0] ?? 0), toNum(args[1]?.[0] ?? 1));
    case 'ROUND': {
      const n = toNum(args[0]?.[0] ?? 0);
      const d = Math.trunc(toNum(args[1]?.[0] ?? 0));
      const f = Math.pow(10, d);
      return Math.round(n * f) / f;
    }
    case 'ROUNDUP': {
      const n = toNum(args[0]?.[0] ?? 0);
      const d = Math.trunc(toNum(args[1]?.[0] ?? 0));
      const f = Math.pow(10, d);
      return (n >= 0 ? Math.ceil(n * f) : Math.floor(n * f)) / f;
    }
    case 'ROUNDDOWN': {
      const n = toNum(args[0]?.[0] ?? 0);
      const d = Math.trunc(toNum(args[1]?.[0] ?? 0));
      const f = Math.pow(10, d);
      return Math.trunc(n * f) / f;
    }
    case 'OR': return flatAll.some((v) => v !== null && v !== '' && toBool(v));
    case 'AND': {
      const vals = flatAll.filter((v) => v !== null && v !== '');
      return vals.length > 0 && vals.every(toBool);
    }
    case 'NOT': return !toBool(args[0]?.[0] ?? false);
    case 'WEEKDAY': {
      const serial = args[0]?.[0];
      if (serial === null || serial === undefined || serial === '') throw new FormulaError('#VALUE!');
      const num = toNum(serial);
      const retType = args[1]?.[0] !== undefined ? Math.trunc(toNum(args[1][0])) : 1;
      const dow = excelSerialToDate(num).getUTCDay();
      if (retType === 2) return dow === 0 ? 7 : dow;
      if (retType === 3) return dow === 0 ? 6 : dow - 1;
      return dow + 1;
    }
    case 'TIME': {
      const h = toNum(args[0]?.[0] ?? 0);
      const m = toNum(args[1]?.[0] ?? 0);
      const s = toNum(args[2]?.[0] ?? 0);
      return ((h * 3600 + m * 60 + s) / 86400) % 1;
    }
    case 'DATE': {
      const y = Math.trunc(toNum(args[0]?.[0] ?? 1900));
      const m = Math.trunc(toNum(args[1]?.[0] ?? 1));
      const d = Math.trunc(toNum(args[2]?.[0] ?? 1));
      return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
    }
    case 'TEXT': {
      const val = args[0]?.[0] ?? '';
      const fmt = toText(args[1]?.[0] ?? 'General');
      return formatCellValue(val, fmt);
    }
    case 'CONCAT':
    case 'CONCATENATE': return flatAll.map(toText).join('');
    case 'LEN': return toText(args[0]?.[0] ?? '').length;
    case 'UPPER': return toText(args[0]?.[0] ?? '').toUpperCase();
    case 'LOWER': return toText(args[0]?.[0] ?? '').toLowerCase();
    case 'TRIM': return toText(args[0]?.[0] ?? '').trim();
    case 'LEFT': return toText(args[0]?.[0] ?? '').slice(0, Math.max(0, Math.trunc(toNum(args[1]?.[0] ?? 1))));
    case 'RIGHT': {
      const s = toText(args[0]?.[0] ?? '');
      const n = Math.max(0, Math.trunc(toNum(args[1]?.[0] ?? 1)));
      return n === 0 ? '' : s.slice(-n);
    }
    case 'COUNTIF': {
      const rangeVals = args[0] ?? [];
      const crit = args[1]?.[0] ?? '';
      return rangeVals.filter((v) => matchCriteria(v, crit)).length;
    }
    case 'SUMIF': {
      const rangeVals = args[0] ?? [];
      const crit = args[1]?.[0] ?? '';
      const sumVals = args[2] ?? rangeVals;
      let total = 0;
      for (let idx = 0; idx < rangeVals.length; idx++) {
        if (matchCriteria(rangeVals[idx] ?? null, crit)) {
          const candidate = sumVals[idx];
          if (typeof candidate === 'number') total += candidate;
        }
      }
      return total;
    }
    default:
      throw new FormulaError('#NAME?');
  }
}
