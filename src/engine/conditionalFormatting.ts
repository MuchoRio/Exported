import type { CellStyle, ConditionalRule, SheetData } from '../types/workbook.ts';
import { colIndexToLetters, formatA1Address, lettersToColIndex, makeCellKey, parseA1Range } from './cellRef.ts';
import { evaluateFormulaString, type EvalContext } from './formulaEvaluator.ts';
import { toArray } from './xlsxStyleParser.ts';

function shiftFormulaRefs(formula: string, dRow: number, dCol: number): string {
  if (dRow === 0 && dCol === 0) return formula;
  // Split by quoted strings so literals are never mutated
  return formula
    .split(/("(?:\\.|[^"])*"|'(?:[^'])*')/g)
    .map((segment, idx) => {
      if (idx % 2 === 1) return segment;
      return segment.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?!\s*\()/gi, (full, colLock, colStr, rowLock, rowStr) => {
        const colIdx = lettersToColIndex(colStr);
        const rowIdx = Number.parseInt(rowStr, 10) - 1;
        if (colIdx < 0 || Number.isNaN(rowIdx) || rowIdx < 0) return full;
        const newCol = colLock === '$' ? colIdx : Math.max(0, colIdx + dCol);
        const newRow = rowLock === '$' ? rowIdx : Math.max(0, rowIdx + dRow);
        return `${colLock}${colIndexToLetters(newCol)}${rowLock}${newRow + 1}`;
      });
    })
    .join('');
}

export function parseConditionalFormatting(
  ws: Record<string, unknown>,
  dxfStyles: Partial<CellStyle>[],
): ConditionalRule[] {
  const rules: ConditionalRule[] = [];
  for (const cfNode of toArray(ws.conditionalFormatting as Record<string, unknown>[])) {
    const sqref = String(cfNode['@_sqref'] ?? '').trim();
    if (!sqref) continue;
    for (const ruleNode of toArray(cfNode.cfRule as Record<string, unknown>[])) {
      const typeRaw = String(ruleNode['@_type'] ?? '');
      if (typeRaw !== 'expression' && typeRaw !== 'cellIs') continue;
      const dxfId = Number(ruleNode['@_dxfId'] ?? -1);
      const dxfStyle = dxfId >= 0 ? dxfStyles[dxfId] : undefined;
      if (!dxfStyle) continue;

      const fVal = toArray(ruleNode.formula as (string | Record<string, unknown>)[])[0];
      const formula = typeof fVal === 'string'
        ? fVal
        : typeof fVal?.['#text'] === 'string'
          ? fVal['#text']
          : '';
      if (!formula) continue;

      rules.push({
        sqref,
        type: typeRaw,
        operator: typeof ruleNode['@_operator'] === 'string' ? ruleNode['@_operator'] : undefined,
        formula,
        dxfStyle,
        priority: Number(ruleNode['@_priority'] ?? 999),
      });
    }
  }
  return rules.sort((a, b) => a.priority - b.priority);
}

function buildCellIsFormula(address: string, operator: string | undefined, rhs: string): string {
  const opMap: Record<string, string> = {
    equal: '=',
    notEqual: '<>',
    greaterThan: '>',
    greaterThanOrEqual: '>=',
    lessThan: '<',
    lessThanOrEqual: '<=',
  };
  const sym = opMap[operator ?? 'equal'] ?? '=';
  return `${address}${sym}${rhs}`;
}

export function applyConditionalFormatting(
  sheet: SheetData,
  sheetsByName: Map<string, SheetData>,
  rules: ConditionalRule[],
): void {
  if (rules.length === 0) return;
  const ctx: EvalContext = { sheetsByName, currentSheet: sheet, visiting: new Set() };

  for (const rule of rules) {
    const ranges = rule.sqref
      .split(/\s+/)
      .map((part) => parseA1Range(part))
      .filter((r): r is NonNullable<typeof r> => r !== null);
    if (ranges.length === 0) continue;
    const anchor = ranges[0]!;

    for (const range of ranges) {
      for (let r = range.startRow; r <= range.endRow; r++) {
        for (let c = range.startCol; c <= range.endCol; c++) {
          const dRow = r - anchor.startRow;
          const dCol = c - anchor.startCol;
          const shifted = shiftFormulaRefs(rule.formula, dRow, dCol);
          const expr =
            rule.type === 'cellIs'
              ? buildCellIsFormula(formatA1Address(r, c), rule.operator, shifted)
              : shifted;

          try {
            ctx.visiting.clear();
            const res = evaluateFormulaString(expr, ctx);
            const matched = typeof res === 'boolean' ? res : typeof res === 'number' && res !== 0;
            if (!matched) continue;

            const key = makeCellKey(r, c);
            const existing = sheet.cells[key];
            if (existing) {
              existing.style = { ...existing.style, ...rule.dxfStyle };
            } else {
              sheet.cells[key] = {
                row: r,
                col: c,
                address: formatA1Address(r, c),
                rawValue: null,
                displayValue: '',
                type: 'empty',
                style: { ...rule.dxfStyle },
              };
            }
          } catch {
            // Skip rule evaluation failures on blank/incompatible cells
          }
        }
      }
    }
  }
}
