import type { CellData, CellScalar, SheetData } from '../types/workbook.ts';
import { makeCellKey, parseA1Address, parseA1Range } from './cellRef.ts';
import { executeBuiltinFunction, FormulaError, toNum, toText } from './formulaFunctions.ts';

export { FormulaError };

type TokenKind = 'num' | 'str' | 'bool' | 'id' | 'op' | 'lparen' | 'rparen' | 'comma' | 'colon' | 'bang';
interface Token {
  kind: TokenKind;
  value: string;
}

function tokenizeFormula(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  while (i < expr.length) {
    const ch = expr[i] ?? '';
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') {
      let str = '';
      i++;
      while (i < expr.length && expr[i] !== '"') {
        if (expr[i] === '\\' && i + 1 < expr.length) i++;
        str += expr[i] ?? '';
        i++;
      }
      i++;
      tokens.push({ kind: 'str', value: str });
      continue;
    }
    if (ch === "'") {
      let quotedId = '';
      i++;
      while (i < expr.length && expr[i] !== "'") {
        quotedId += expr[i] ?? '';
        i++;
      }
      i++;
      tokens.push({ kind: 'id', value: quotedId });
      continue;
    }
    if (/\d/.test(ch) || (ch === '.' && /\d/.test(expr[i + 1] ?? ''))) {
      let numStr = '';
      while (i < expr.length && /[\d.]/.test(expr[i] ?? '')) {
        numStr += expr[i] ?? '';
        i++;
      }
      tokens.push({ kind: 'num', value: numStr });
      continue;
    }
    const twoChar = expr.slice(i, i + 2);
    if (twoChar === '<=' || twoChar === '>=' || twoChar === '<>') {
      tokens.push({ kind: 'op', value: twoChar });
      i += 2;
      continue;
    }
    if ('+-*/^&=<>'.includes(ch)) { tokens.push({ kind: 'op', value: ch }); i++; continue; }
    if (ch === '(') { tokens.push({ kind: 'lparen', value: ch }); i++; continue; }
    if (ch === ')') { tokens.push({ kind: 'rparen', value: ch }); i++; continue; }
    if (ch === ',' || ch === ';') { tokens.push({ kind: 'comma', value: ',' }); i++; continue; }
    if (ch === ':') { tokens.push({ kind: 'colon', value: ch }); i++; continue; }
    if (ch === '!') { tokens.push({ kind: 'bang', value: ch }); i++; continue; }
    if (/[A-Za-z_$#]/.test(ch)) {
      let ident = '';
      while (i < expr.length && /[A-Za-z0-9_.$#?]/.test(expr[i] ?? '')) {
        ident += expr[i] ?? '';
        i++;
      }
      const upper = ident.toUpperCase();
      tokens.push({ kind: upper === 'TRUE' || upper === 'FALSE' ? 'bool' : 'id', value: upper === 'TRUE' || upper === 'FALSE' ? upper : ident });
      continue;
    }
    throw new FormulaError('#ERROR!');
  }
  return tokens;
}

export interface EvalContext {
  sheetsByName: Map<string, SheetData>;
  currentSheet: SheetData;
  visiting: Set<string>;
}

function resolveCellValue(ctx: EvalContext, sheet: SheetData, row: number, col: number): CellScalar {
  const key = makeCellKey(row, col);
  const cell = sheet.cells[key];
  if (!cell) return null;
  if (cell.isError && cell.errorCode) throw new FormulaError(cell.errorCode);
  if (cell.formula && cell.rawValue === null) {
    const visitKey = `${sheet.name}!${key}`;
    if (ctx.visiting.has(visitKey)) throw new FormulaError('#REF!');
    ctx.visiting.add(visitKey);
    try {
      const computed = evaluateFormulaString(cell.formula, ctx);
      cell.rawValue = computed;
      cell.evaluatedByEngine = true;
      return computed;
    } finally {
      ctx.visiting.delete(visitKey);
    }
  }
  return cell.rawValue;
}

function collectRangeValues(ctx: EvalContext, rangeExpr: string): CellScalar[] {
  const parsed = parseA1Range(rangeExpr);
  if (!parsed) throw new FormulaError('#REF!');
  const targetSheet = parsed.sheetName
    ? ctx.sheetsByName.get(parsed.sheetName.toLowerCase()) ?? ctx.currentSheet
    : ctx.currentSheet;
  const values: CellScalar[] = [];
  for (let r = parsed.startRow; r <= parsed.endRow; r++) {
    for (let c = parsed.startCol; c <= parsed.endCol; c++) {
      values.push(resolveCellValue(ctx, targetSheet, r, c));
    }
  }
  return values;
}

export function evaluateFormulaString(formula: string, ctx: EvalContext): CellScalar {
  const raw = formula.trim().replace(/^=/, '');
  if (!raw) return '';
  const tokens = tokenizeFormula(raw);
  let pos = 0;
  const peek = (): Token | undefined => tokens[pos];
  const consume = (): Token | undefined => tokens[pos++];

  const evalComparison = (): CellScalar => {
    let left = evalConcat();
    while (peek()?.kind === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek()?.value ?? '')) {
      const op = consume()!.value;
      const right = evalConcat();
      const lNum = typeof left === 'number' ? left : Number(left);
      const rNum = typeof right === 'number' ? right : Number(right);
      const cmpNumeric = typeof left === 'number' || typeof right === 'number';
      if (cmpNumeric && !Number.isNaN(lNum) && !Number.isNaN(rNum)) {
        left = op === '=' ? lNum === rNum : op === '<>' ? lNum !== rNum : op === '<' ? lNum < rNum : op === '>' ? lNum > rNum : op === '<=' ? lNum <= rNum : lNum >= rNum;
      } else {
        const ls = toText(left).toLowerCase();
        const rs = toText(right).toLowerCase();
        left = op === '=' ? ls === rs : op === '<>' ? ls !== rs : op === '<' ? ls < rs : op === '>' ? ls > rs : op === '<=' ? ls <= rs : ls >= rs;
      }
    }
    return left;
  };

  const evalConcat = (): CellScalar => {
    let left = evalAddSub();
    while (peek()?.kind === 'op' && peek()?.value === '&') {
      consume();
      left = toText(left) + toText(evalAddSub());
    }
    return left;
  };

  const evalAddSub = (): CellScalar => {
    let left = evalMulDiv();
    while (peek()?.kind === 'op' && (peek()?.value === '+' || peek()?.value === '-')) {
      const op = consume()!.value;
      const right = evalMulDiv();
      left = op === '+' ? toNum(left) + toNum(right) : toNum(left) - toNum(right);
    }
    return left;
  };

  const evalMulDiv = (): CellScalar => {
    let left = evalPower();
    while (peek()?.kind === 'op' && (peek()?.value === '*' || peek()?.value === '/')) {
      const op = consume()!.value;
      const rhs = toNum(evalPower());
      if (op === '/') {
        if (rhs === 0) throw new FormulaError('#DIV/0!');
        left = toNum(left) / rhs;
      } else {
        left = toNum(left) * rhs;
      }
    }
    return left;
  };

  const evalPower = (): CellScalar => {
    const base = evalUnary();
    if (peek()?.kind === 'op' && peek()?.value === '^') {
      consume();
      return Math.pow(toNum(base), toNum(evalPower()));
    }
    return base;
  };

  const evalUnary = (): CellScalar => {
    if (peek()?.kind === 'op' && (peek()?.value === '-' || peek()?.value === '+')) {
      const op = consume()!.value;
      const val = toNum(evalUnary());
      return op === '-' ? -val : val;
    }
    return evalPrimary();
  };

  const readArgAsValues = (): CellScalar[] => {
    if (peek()?.kind === 'id') {
      const t0 = tokens[pos];
      const t1 = tokens[pos + 1];
      const t2 = tokens[pos + 2];
      if (t0 && t1?.kind === 'colon' && t2?.kind === 'id') {
        pos += 3;
        return collectRangeValues(ctx, `${t0.value}:${t2.value}`);
      }
      if (t0 && t1?.kind === 'bang' && t2?.kind === 'id' && tokens[pos + 3]?.kind === 'colon' && tokens[pos + 4]?.kind === 'id') {
        const rangeExpr = `${t0.value}!${t2.value}:${tokens[pos + 4]!.value}`;
        pos += 5;
        return collectRangeValues(ctx, rangeExpr);
      }
    }
    return [evalComparison()];
  };

  const callFn = (name: string): CellScalar => {
    if (name.toUpperCase() === 'IF') {
      const cond = evalComparison();
      let trueVal: CellScalar = true;
      let falseVal: CellScalar = false;
      if (peek()?.kind === 'comma') { consume(); trueVal = evalComparison(); }
      if (peek()?.kind === 'comma') { consume(); falseVal = evalComparison(); }
      if (peek()?.kind === 'rparen') consume();
      const truthy = typeof cond === 'boolean' ? cond : toNum(cond) !== 0;
      return truthy ? trueVal : falseVal;
    }
    const args: CellScalar[][] = [];
    if (peek()?.kind !== 'rparen') {
      args.push(readArgAsValues());
      while (peek()?.kind === 'comma') { consume(); args.push(readArgAsValues()); }
    }
    if (peek()?.kind === 'rparen') consume();
    return executeBuiltinFunction(name, args);
  };

  const evalPrimary = (): CellScalar => {
    const tok = consume();
    if (!tok) throw new FormulaError('#ERROR!');
    if (tok.kind === 'num') return Number(tok.value);
    if (tok.kind === 'str') return tok.value;
    if (tok.kind === 'bool') return tok.value === 'TRUE';
    if (tok.kind === 'lparen') {
      const val = evalComparison();
      if (peek()?.kind === 'rparen') consume();
      return val;
    }
    if (tok.kind === 'id') {
      if (tok.value.startsWith('#')) throw new FormulaError(tok.value);
      if (peek()?.kind === 'lparen') { consume(); return callFn(tok.value); }
      if (peek()?.kind === 'bang' && tokens[pos + 1]?.kind === 'id') {
        consume();
        const cellTok = consume()!;
        const targetSheet = ctx.sheetsByName.get(tok.value.toLowerCase()) ?? ctx.currentSheet;
        const addr = parseA1Address(cellTok.value);
        if (!addr) throw new FormulaError('#REF!');
        return resolveCellValue(ctx, targetSheet, addr.row, addr.col);
      }
      const addr = parseA1Address(tok.value);
      if (addr) return resolveCellValue(ctx, ctx.currentSheet, addr.row, addr.col);
      throw new FormulaError('#NAME?');
    }
    throw new FormulaError('#ERROR!');
  };

  return evalComparison();
}

export function evaluateWorkbookFormulas(sheets: SheetData[]): void {
  const sheetsByName = new Map<string, SheetData>();
  for (const s of sheets) sheetsByName.set(s.name.toLowerCase(), s);

  for (const sheet of sheets) {
    const ctx: EvalContext = { sheetsByName, currentSheet: sheet, visiting: new Set() };
    for (const cell of Object.values(sheet.cells) as CellData[]) {
      if (!cell.formula || cell.rawValue !== null || cell.isError) continue;
      const visitKey = `${sheet.name}!${makeCellKey(cell.row, cell.col)}`;
      ctx.visiting.clear();
      ctx.visiting.add(visitKey);
      try {
        const result = evaluateFormulaString(cell.formula, ctx);
        cell.rawValue = result;
        cell.evaluatedByEngine = true;
        cell.type = typeof result === 'number' ? 'number' : typeof result === 'boolean' ? 'boolean' : 'string';
      } catch (err) {
        const code = err instanceof FormulaError ? err.code : '#ERROR!';
        cell.isError = true;
        cell.errorCode = code;
        cell.type = 'error';
        cell.rawValue = code;
        cell.displayValue = code;
      }
    }
  }
}
