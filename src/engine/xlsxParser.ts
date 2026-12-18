import { unzipSync, strFromU8 } from 'fflate';
import { XMLParser } from 'fast-xml-parser';
import type { CellData, CellScalar, MergedRange, SheetData, WorkbookData } from '../types/workbook.ts';
import { formatA1Address, makeCellKey, parseA1Address, parseA1Range } from './cellRef.ts';
import { applyConditionalFormatting, parseConditionalFormatting } from './conditionalFormatting.ts';
import { evaluateWorkbookFormulas } from './formulaEvaluator.ts';
import { parseSheetDrawings } from './xlsxDrawingParser.ts';
import { formatCellValue, isDateFormat } from './xlsxNumberFormat.ts';
import { parseStylesXml, parseThemeColors, toArray } from './xlsxStyleParser.ts';

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
});

export function decodeXmlEntities(input: string): string {
  return input
    .replace(/_x([0-9a-fA-F]{4})_/g, (_, hex) => String.fromCharCode(Number.parseInt(hex, 16)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(Number.parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(Number.parseInt(dec, 10)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function parseXmlSafe(files: Record<string, Uint8Array>, path: string): Record<string, unknown> | null {
  const bytes = files[path];
  if (!bytes) return null;
  return xmlParser.parse(strFromU8(bytes)) as Record<string, unknown>;
}

function extractText(node: unknown): string {
  if (typeof node === 'string' || typeof node === 'number') return decodeXmlEntities(String(node));
  if (!node || typeof node !== 'object') return '';
  const obj = node as Record<string, unknown>;
  if (typeof obj['#text'] === 'string' || typeof obj['#text'] === 'number') {
    return decodeXmlEntities(String(obj['#text']));
  }
  return '';
}

function parseSharedStrings(files: Record<string, Uint8Array>): string[] {
  const doc = parseXmlSafe(files, 'xl/sharedStrings.xml');
  if (!doc) return [];
  const sst = doc.sst as Record<string, unknown> | undefined;
  return toArray(sst?.si as Record<string, unknown>[]).map((si) => {
    if (si.t !== undefined) return extractText(si.t);
    if (si.r !== undefined) {
      return toArray(si.r as Record<string, unknown>[]).map((run) => extractText(run.t)).join('');
    }
    return '';
  });
}

function resolveSheetTargets(files: Record<string, Uint8Array>): Array<{ name: string; target: string }> {
  const wbDoc = parseXmlSafe(files, 'xl/workbook.xml');
  const relsDoc = parseXmlSafe(files, 'xl/_rels/workbook.xml.rels');
  const relMap = new Map<string, string>();
  const relRoot = relsDoc?.Relationships as Record<string, unknown> | undefined;
  for (const rel of toArray(relRoot?.Relationship as Record<string, unknown>[])) {
    const id = rel['@_Id'];
    const target = rel['@_Target'];
    if (typeof id === 'string' && typeof target === 'string') {
      const normalized = target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^xl\//, '')}`;
      relMap.set(id, normalized);
    }
  }
  const wb = wbDoc?.workbook as Record<string, unknown> | undefined;
  const sheetsNode = wb?.sheets as Record<string, unknown> | undefined;
  return toArray(sheetsNode?.sheet as Record<string, unknown>[]).map((s, idx) => {
    const name = String(s['@_name'] ?? `Sheet${idx + 1}`);
    const rId = String(s['@_r:id'] ?? '');
    const target = relMap.get(rId) ?? `xl/worksheets/sheet${idx + 1}.xml`;
    return { name, target };
  });
}

export function parseXlsxBytes(bytes: Uint8Array, fileName: string, id: string): WorkbookData {
  const files = unzipSync(bytes);
  const sharedStrings = parseSharedStrings(files);
  const themeColors = parseThemeColors(parseXmlSafe(files, 'xl/theme/theme1.xml'));
  const { cellStyles, numFmtIds, dxfStyles } = parseStylesXml(parseXmlSafe(files, 'xl/styles.xml'), themeColors);
  const targets = resolveSheetTargets(files);
  const pendingCfRules: Array<ReturnType<typeof parseConditionalFormatting>> = [];

  const sheets: SheetData[] = targets.map((meta, sheetIdx) => {
    const wsDoc = parseXmlSafe(files, meta.target);
    const ws = (wsDoc?.worksheet as Record<string, unknown> | undefined) ?? {};
    const cells: Record<string, CellData> = {};
    const colWidths: Record<number, number> = {};
    const rowHeights: Record<number, number> = {};
    const merges: MergedRange[] = [];
    let maxRow = 0;
    let maxCol = 0;
    let hasExplicitBorders = false;

    const formatPr = ws.sheetFormatPr as Record<string, unknown> | undefined;
    const defaultRowHeightPt = Number(formatPr?.['@_defaultRowHeight'] ?? 15) || 15;
    const defaultColWidthChars = Number(formatPr?.['@_defaultColWidth'] ?? 9) || 9;

    const colsNode = ws.cols as Record<string, unknown> | undefined;
    for (const colDef of toArray(colsNode?.col as Record<string, unknown>[])) {
      const min = Number(colDef['@_min'] ?? 1) - 1;
      const max = Number(colDef['@_max'] ?? min + 1) - 1;
      const width = Number(colDef['@_width'] ?? defaultColWidthChars);
      const isHidden = colDef['@_hidden'] === '1';
      for (let c = min; c <= max; c++) colWidths[c] = isHidden ? 0 : width;
    }

    const sheetData = ws.sheetData as Record<string, unknown> | undefined;
    for (const rowNode of toArray(sheetData?.row as Record<string, unknown>[])) {
      const rowNum = Number(rowNode['@_r'] ?? 1) - 1;
      if (rowNode['@_ht'] !== undefined) rowHeights[rowNum] = Number(rowNode['@_ht']);
      for (const cNode of toArray(rowNode.c as Record<string, unknown>[])) {
        const parsed = parseA1Address(String(cNode['@_r'] ?? ''));
        if (!parsed) continue;
        const { row, col } = parsed;
        maxRow = Math.max(maxRow, row + 1);
        maxCol = Math.max(maxCol, col + 1);

        const styleIdx = Number(cNode['@_s'] ?? 0);
        const style = cellStyles[styleIdx] ?? {};
        if (style.borderTop || style.borderRight || style.borderBottom || style.borderLeft) {
          hasExplicitBorders = true;
        }
        const fmtId = numFmtIds[styleIdx];
        const cellTypeAttr = String(cNode['@_t'] ?? 'n');
        const formulaText = cNode.f !== undefined ? extractText(cNode.f) : undefined;
        const rawV = cNode.v !== undefined ? extractText(cNode.v) : undefined;

        let rawValue: CellScalar = null;
        let type: CellData['type'] = 'empty';
        let isError = false;
        let errorCode: string | undefined;

        if (cellTypeAttr === 's' && rawV !== undefined) {
          rawValue = sharedStrings[Number(rawV)] ?? '';
          type = 'string';
        } else if (cellTypeAttr === 'inlineStr') {
          const isNode = cNode.is as Record<string, unknown> | undefined;
          rawValue = isNode?.t !== undefined ? extractText(isNode.t) : '';
          type = 'string';
        } else if (cellTypeAttr === 'b' && rawV !== undefined) {
          rawValue = rawV === '1' || rawV.toLowerCase() === 'true';
          type = 'boolean';
        } else if (cellTypeAttr === 'e' && rawV !== undefined) {
          errorCode = rawV.trim().startsWith('#') ? rawV.trim() : '#ERROR!';
          rawValue = errorCode;
          type = 'error';
          isError = true;
        } else if (cellTypeAttr === 'str' && rawV !== undefined) {
          rawValue = rawV;
          type = 'string';
        } else if (rawV !== undefined && rawV !== '') {
          const num = Number(rawV);
          if (!Number.isNaN(num)) {
            rawValue = num;
            type = isDateFormat(style.numFmt, fmtId) ? 'date' : 'number';
          } else {
            rawValue = rawV;
            type = 'string';
          }
        }

        if (formulaText && rawV === undefined) {
          type = 'formula';
          rawValue = null;
        }

        const displayValue = isError ? errorCode ?? '#ERROR!' : formatCellValue(rawValue, style.numFmt, fmtId);
        cells[makeCellKey(row, col)] = {
          row, col, address: formatA1Address(row, col),
          rawValue, displayValue, formula: formulaText, type, style, isError, errorCode,
        };
      }
    }

    const mergeNode = ws.mergeCells as Record<string, unknown> | undefined;
    for (const mc of toArray(mergeNode?.mergeCell as Record<string, unknown>[])) {
      const range = parseA1Range(String(mc['@_ref'] ?? ''));
      if (range) {
        merges.push({ startRow: range.startRow, startCol: range.startCol, endRow: range.endRow, endCol: range.endCol });
        maxRow = Math.max(maxRow, range.endRow + 1);
        maxCol = Math.max(maxCol, range.endCol + 1);
      }
    }

    const drawingNode = toArray(ws.drawing as Record<string, unknown>[])[0];
    const images = parseSheetDrawings(files, meta.target, drawingNode?.['@_r:id'] as string | undefined);
    for (const img of images) {
      maxRow = Math.max(maxRow, img.toRow + 1);
      maxCol = Math.max(maxCol, img.toCol + 1);
    }

    pendingCfRules.push(parseConditionalFormatting(ws, dxfStyles));

    let frozenRows = 0;
    let frozenCols = 0;
    const sv = toArray((ws.sheetViews as Record<string, unknown> | undefined)?.sheetView as Record<string, unknown>[])[0];
    const pane = sv?.pane as Record<string, unknown> | undefined;
    if (pane) {
      frozenRows = Number(pane['@_ySplit'] ?? 0) || 0;
      frozenCols = Number(pane['@_xSplit'] ?? 0) || 0;
    }

    const sheetPr = ws.sheetPr as Record<string, unknown> | undefined;
    const pageSetUpPr = sheetPr?.pageSetUpPr as Record<string, unknown> | undefined;
    const fitToPage = pageSetUpPr?.['@_fitToPage'] === '1' || pageSetUpPr?.['@_fitToPage'] === true;
    const pageSetup = ws.pageSetup as Record<string, unknown> | undefined;
    const orient = pageSetup?.['@_orientation'];
    const defaultOrientation = orient === 'landscape' || orient === 'portrait' ? orient : undefined;

    return {
      name: meta.name, index: sheetIdx, rows: maxRow, cols: maxCol, cells, merges,
      colWidths, rowHeights, frozenRows, frozenCols, defaultOrientation, images,
      defaultRowHeightPt, defaultColWidthChars, hasExplicitBorders, fitToPage,
      pageScale: pageSetup?.['@_scale'] ? Number(pageSetup['@_scale']) : undefined,
      paperSizeCode: pageSetup?.['@_paperSize'] ? Number(pageSetup['@_paperSize']) : undefined,
    };
  });

  evaluateWorkbookFormulas(sheets);
  const sheetsByName = new Map<string, SheetData>();
  for (const s of sheets) sheetsByName.set(s.name.toLowerCase(), s);

  sheets.forEach((sheet, idx) => {
    for (const cell of Object.values(sheet.cells)) {
      if (cell.evaluatedByEngine && !cell.isError) {
        cell.displayValue = formatCellValue(cell.rawValue, cell.style.numFmt);
      }
    }
    applyConditionalFormatting(sheet, sheetsByName, pendingCfRules[idx] ?? []);
  });

  return { id, fileName, fileSize: bytes.byteLength, sourceType: 'xlsx', sheets, parsedAt: Date.now() };
}
