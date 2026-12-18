import type { CellData, CellScalar, SheetData, WorkbookData } from '../types/workbook.ts';
import { formatA1Address, makeCellKey } from './cellRef.ts';

function detectDelimiter(sample: string, fileName: string): string {
  if (fileName.toLowerCase().endsWith('.tsv')) return '\t';
  const firstLine = sample.split(/\r?\n/, 1)[0] ?? '';
  const candidates = [',', ';', '\t'];
  let best = ',';
  let bestCount = -1;
  for (const sep of candidates) {
    const count = firstLine.split(sep).length - 1;
    if (count > bestCount) {
      bestCount = count;
      best = sep;
    }
  }
  return best;
}

function parseDelimitedRows(text: string, delimiter: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

  const cleanText = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  for (let i = 0; i < cleanText.length; i++) {
    const ch = cleanText[i] ?? '';
    if (inQuotes) {
      if (ch === '"') {
        if (cleanText[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      row.push(field);
      field = '';
    } else if (ch === '\r') {
      if (cleanText[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

export function parseCsvBytes(bytes: Uint8Array, fileName: string, id: string): WorkbookData {
  const text = new TextDecoder('utf-8').decode(bytes);
  const delimiter = detectDelimiter(text, fileName);
  const grid = parseDelimitedRows(text, delimiter);
  const cells: Record<string, CellData> = {};
  let maxCols = 0;

  grid.forEach((cols, rIdx) => {
    maxCols = Math.max(maxCols, cols.length);
    cols.forEach((rawStr, cIdx) => {
      const trimmed = rawStr.trim();
      let rawValue: CellScalar = rawStr;
      let type: CellData['type'] = trimmed === '' ? 'empty' : 'string';

      if (trimmed !== '' && /^-?\d+(?:\.\d+)?$/.test(trimmed)) {
        rawValue = Number(trimmed);
        type = 'number';
      } else if (trimmed.toUpperCase() === 'TRUE' || trimmed.toUpperCase() === 'FALSE') {
        rawValue = trimmed.toUpperCase() === 'TRUE';
        type = 'boolean';
      }

      const isHeader = rIdx === 0;
      cells[makeCellKey(rIdx, cIdx)] = {
        row: rIdx,
        col: cIdx,
        address: formatA1Address(rIdx, cIdx),
        rawValue,
        displayValue: rawStr,
        type,
        style: {
          bold: isHeader,
          bgColor: isHeader ? '#F1F5F9' : undefined,
          align: type === 'number' ? 'right' : 'left',
          wrapText: true,
        },
      };
    });
  });

  const sheetName = fileName.replace(/\.(csv|tsv)$/i, '').slice(0, 31) || 'Data';
  const sheet: SheetData = {
    name: sheetName,
    index: 0,
    rows: grid.length,
    cols: maxCols,
    cells,
    merges: [],
    colWidths: {},
    rowHeights: {},
    frozenRows: grid.length > 1 ? 1 : 0,
    frozenCols: 0,
    images: [],
    defaultRowHeightPt: 15,
    defaultColWidthChars: 10,
    hasExplicitBorders: false,
    fitToPage: false,
  };

  return {
    id,
    fileName,
    fileSize: bytes.byteLength,
    sourceType: delimiter === '\t' ? 'tsv' : 'csv',
    sheets: [sheet],
    parsedAt: Date.now(),
  };
}
