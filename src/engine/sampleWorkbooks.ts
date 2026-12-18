import { strToU8, zipSync } from 'fflate';
import { formatA1Address } from './cellRef.ts';

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

interface RawCellInput {
  r: number;
  c: number;
  v?: string | number;
  f?: string;
  s?: number;
  e?: string;
}

interface SheetSpec {
  name: string;
  colWidths: number[];
  merges?: string[];
  frozenRows?: number;
  cells: RawCellInput[];
}

function buildXlsxBytes(sheets: SheetSpec[]): Uint8Array {
  const sharedStrings: string[] = [];
  const ssIndex = new Map<string, number>();

  const internStr = (s: string): number => {
    const existing = ssIndex.get(s);
    if (existing !== undefined) return existing;
    const idx = sharedStrings.length;
    sharedStrings.push(s);
    ssIndex.set(s, idx);
    return idx;
  };

  const files: Record<string, Uint8Array> = {};

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;Rp&quot;#,##0"/></numFmts><fonts count="4"><font><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font><font><b/><sz val="13"/><color rgb="FF0F766E"/><name val="Calibri"/></font></fonts><fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0F766E"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border></borders><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="1"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf numFmtId="164" fontId="0" fillId="0" borderId="1" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf><xf numFmtId="164" fontId="2" fillId="3" borderId="1" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf><xf numFmtId="0" fontId="3" fillId="0" borderId="0" applyFont="1"/><xf numFmtId="0" fontId="2" fillId="4" borderId="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf></cellXfs></styleSheet>`;

  files['xl/styles.xml'] = strToU8(stylesXml);

  const sheetMetaXml = sheets
    .map((s, idx) => `<sheet name="${escapeXml(s.name)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`)
    .join('');

  files['xl/workbook.xml'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>${sheetMetaXml}</sheets>
</workbook>`,
  );

  const relsXml = sheets
    .map((_, idx) => `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`)
    .join('');

  files['xl/_rels/workbook.xml.rels'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${relsXml}
  <Relationship Id="rId98" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`,
  );

  sheets.forEach((sheet, idx) => {
    const rowsMap = new Map<number, RawCellInput[]>();
    for (const c of sheet.cells) {
      const list = rowsMap.get(c.r) ?? [];
      list.push(c);
      rowsMap.set(c.r, list);
    }
    const colsXml = sheet.colWidths
      .map((w, ci) => `<col min="${ci + 1}" max="${ci + 1}" width="${w}" customWidth="1"/>`)
      .join('');

    const rowsXml = [...rowsMap.entries()]
      .sort((a, b) => a[0] - b[0])
      .map(([rIdx, rowCells]) => {
        const cNodes = rowCells
          .sort((a, b) => a.c - b.c)
          .map((cell) => {
            const addr = formatA1Address(cell.r, cell.c);
            const sAttr = cell.s !== undefined ? ` s="${cell.s}"` : ' s="0"';
            if (cell.e) return `<c r="${addr}"${sAttr} t="e"><v>${escapeXml(cell.e)}</v></c>`;
            if (cell.f) {
              const vTag = cell.v !== undefined ? `<v>${escapeXml(String(cell.v))}</v>` : '';
              return `<c r="${addr}"${sAttr}><f>${escapeXml(cell.f)}</f>${vTag}</c>`;
            }
            if (typeof cell.v === 'number') return `<c r="${addr}"${sAttr}><v>${cell.v}</v></c>`;
            const idxStr = internStr(String(cell.v ?? ''));
            return `<c r="${addr}"${sAttr} t="s"><v>${idxStr}</v></c>`;
          })
          .join('');
        return `<row r="${rIdx + 1}">${cNodes}</row>`;
      })
      .join('');

    const mergesXml = sheet.merges?.length
      ? `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>`
      : '';

    const viewXml = sheet.frozenRows
      ? `<sheetViews><sheetView workbookViewId="0"><pane ySplit="${sheet.frozenRows}" state="frozen"/></sheetView></sheetViews>`
      : '';

    files[`xl/worksheets/sheet${idx + 1}.xml`] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  ${viewXml}
  <cols>${colsXml}</cols>
  <sheetData>${rowsXml}</sheetData>
  ${mergesXml}
</worksheet>`,
    );
  });

  const ssItems = sharedStrings.map((s) => `<si><t>${escapeXml(s)}</t></si>`).join('');
  files['xl/sharedStrings.xml'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">${ssItems}</sst>`,
  );

  return zipSync(files);
}

export interface SampleSpec {
  id: string;
  title: string;
  fileName: string;
  summary: string;
  bytes: () => Uint8Array;
}

export const SAMPLE_WORKBOOKS: SampleSpec[] = [
  {
    id: 'finance-q4',
    title: 'Q4 Financial P&L',
    fileName: 'Q4_Financial_Report.xlsx',
    summary: '2 sheets, Rp currency, merged title, live SUM/IF formulas',
    bytes: () =>
      buildXlsxBytes([
        {
          name: 'Summary P&L',
          colWidths: [24, 18, 18, 18, 18],
          merges: ['A1:E1'],
          frozenRows: 2,
          cells: [
            { r: 0, c: 0, v: 'Q4 2026 Consolidated P&L Summary', s: 4 },
            { r: 1, c: 0, v: 'Line Item', s: 1 },
            { r: 1, c: 1, v: 'October', s: 1 },
            { r: 1, c: 2, v: 'November', s: 1 },
            { r: 1, c: 3, v: 'December', s: 1 },
            { r: 1, c: 4, v: 'Q4 Total', s: 1 },
            { r: 2, c: 0, v: 'Gross Revenue' },
            { r: 2, c: 1, v: 42500000, s: 2 },
            { r: 2, c: 2, v: 48900000, s: 2 },
            { r: 2, c: 3, v: 55200000, s: 2 },
            { r: 2, c: 4, f: 'SUM(B3:D3)', s: 3 },
            { r: 3, c: 0, v: 'Cloud & Infrastructure' },
            { r: 3, c: 1, v: 11200000, s: 2 },
            { r: 3, c: 2, v: 11850000, s: 2 },
            { r: 3, c: 3, v: 12400000, s: 2 },
            { r: 3, c: 4, f: 'SUM(B4:D4)', s: 3 },
            { r: 4, c: 0, v: 'Engineering Payroll' },
            { r: 4, c: 1, v: 18500000, s: 2 },
            { r: 4, c: 2, v: 18500000, s: 2 },
            { r: 4, c: 3, v: 19200000, s: 2 },
            { r: 4, c: 4, f: 'SUM(B5:D5)', s: 3 },
            { r: 5, c: 0, v: 'Net Operating Margin', s: 3 },
            { r: 5, c: 1, f: 'B3-B4-B5', s: 3 },
            { r: 5, c: 2, f: 'C3-C4-C5', s: 3 },
            { r: 5, c: 3, f: 'D3-D4-D5', s: 3 },
            { r: 5, c: 4, f: 'SUM(B6:D6)', s: 3 },
            { r: 6, c: 0, v: 'Target Status' },
            { r: 6, c: 4, f: 'IF(E6>40000000,"EXCEEDED","ON TRACK")', s: 5 },
          ],
        },
        {
          name: 'Channel Mix',
          colWidths: [22, 16, 16, 16],
          frozenRows: 1,
          cells: [
            { r: 0, c: 0, v: 'Channel', s: 1 },
            { r: 0, c: 1, v: 'Transactions', s: 1 },
            { r: 0, c: 2, v: 'Revenue', s: 1 },
            { r: 0, c: 3, v: 'Avg Ticket', s: 1 },
            { r: 1, c: 0, v: 'Mobile App' },
            { r: 1, c: 1, v: 1420 },
            { r: 1, c: 2, v: 89600000, s: 2 },
            { r: 1, c: 3, f: 'ROUND(C2/B2,0)', s: 2 },
            { r: 2, c: 0, v: 'Enterprise API' },
            { r: 2, c: 1, v: 310 },
            { r: 2, c: 2, v: 57000000, s: 2 },
            { r: 2, c: 3, f: 'ROUND(C3/B3,0)', s: 2 },
          ],
        },
      ]),
  },
  {
    id: 'qa-matrix-14',
    title: 'Wide QA Matrix (14 Cols)',
    fileName: 'QA_Test_Matrix_14Cols.xlsx',
    summary: '14 columns, 36 rows, wrapped test cases for responsive landscape fit',
    bytes: () => {
      const headers = [
        'TC ID', 'Module', 'Feature', 'Platform', 'Priority', 'Precondition',
        'Test Action', 'Expected Result', 'Test Data', 'Status', 'PIC', 'Env', 'Duration', 'Notes',
      ];
      const cells: RawCellInput[] = headers.map((h, c) => ({ r: 0, c, v: h, s: 1 }));
      for (let i = 1; i <= 35; i++) {
        cells.push(
          { r: i, c: 0, v: `TC-${String(i).padStart(3, '0')}` },
          { r: i, c: 1, v: i % 2 === 0 ? 'Transfer' : 'Top Up' },
          { r: i, c: 2, v: i % 3 === 0 ? 'QRIS Merchant' : 'Pulsa Prabayar' },
          { r: i, c: 3, v: i % 2 === 0 ? 'Android' : 'iOS' },
          { r: i, c: 4, v: i <= 10 ? 'P0' : 'P1', s: i <= 10 ? 5 : 0 },
          { r: i, c: 5, v: 'Authenticated user with active session and verified PIN' },
          { r: i, c: 6, v: 'Enter valid customer ID and submit transaction confirmation sheet' },
          { r: i, c: 7, v: 'Receipt screen renders reference ID and updated balance accurately' },
          { r: i, c: 8, v: `08170000${String(i).padStart(4, '0')}` },
          { r: i, c: 9, v: i % 7 === 0 ? 'FAIL' : 'PASS' },
          { r: i, c: 10, v: 'QA Lead' },
          { r: i, c: 11, v: 'UAT' },
          { r: i, c: 12, v: 4 + (i % 6) },
          { r: i, c: 13, v: i % 7 === 0 ? 'Timeout on slow gateway retry' : 'Verified clean' },
        );
      }
      return buildXlsxBytes([
        {
          name: 'UAT Regression',
          colWidths: [10, 12, 16, 10, 9, 26, 28, 28, 15, 9, 8, 8, 10, 22],
          frozenRows: 1,
          cells,
        },
      ]);
    },
  },
  {
    id: 'formula-audit',
    title: 'Formula & Error Audit',
    fileName: 'Formula_Audit_Sample.xlsx',
    summary: 'Demonstrates uncached formula evaluation and #DIV/0! pre-export alert',
    bytes: () =>
      buildXlsxBytes([
        {
          name: 'Audit Sheet',
          colWidths: [22, 14, 14, 18, 18],
          frozenRows: 1,
          cells: [
            { r: 0, c: 0, v: 'Department', s: 1 },
            { r: 0, c: 1, v: 'Budget', s: 1 },
            { r: 0, c: 2, v: 'Actual', s: 1 },
            { r: 0, c: 3, v: 'Variance', s: 1 },
            { r: 0, c: 4, v: 'Utilization', s: 1 },
            { r: 1, c: 0, v: 'Platform Core' },
            { r: 1, c: 1, v: 12000, s: 2 },
            { r: 1, c: 2, v: 10800, s: 2 },
            { r: 1, c: 3, f: 'B2-C2', s: 2 },
            { r: 1, c: 4, f: 'ROUND(C2/B2*100,1)' },
            { r: 2, c: 0, v: 'Zero-Budget Team' },
            { r: 2, c: 1, v: 0, s: 2 },
            { r: 2, c: 2, v: 500, s: 2 },
            { r: 2, c: 3, f: 'B3-C3', s: 2 },
            { r: 2, c: 4, f: 'C3/B3' },
            { r: 3, c: 0, v: 'Total Evaluated', s: 3 },
            { r: 3, c: 1, f: 'SUM(B2:B3)', s: 3 },
            { r: 3, c: 2, f: 'SUM(C2:C3)', s: 3 },
            { r: 3, c: 3, f: 'SUM(D2:D3)', s: 3 },
            { r: 3, c: 4, v: 'Check Insights tab', s: 5 },
          ],
        },
      ]),
  },
];
